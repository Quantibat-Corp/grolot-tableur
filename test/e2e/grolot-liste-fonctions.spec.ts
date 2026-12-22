import type { Frame, Page } from '@playwright/test';
import { ouvrir, point } from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/**
 * Liste des fonctions proposée pendant la saisie d'une formule : une liste que la frappe suivante a rendue sans objet
 * ne s'ouvre plus, et Entrée valide toujours la case.
 */

const caseD2 = (frame: Frame) =>
  frame.evaluate(() => {
    const wb = (window as any).Asc.editor.wb;
    const cellule = wb.getWorksheet().model.getCell3(1, 3);
    return { formule: cellule.getFormula(), saisie: wb.getCellEditMode() };
  });
const listeOuverte = (frame: Frame) =>
  frame.evaluate(() => document.getElementById('menu-formula-selection')?.classList.contains('open') ?? false);

/** Frappe reçue d'un seul tenant par un éditeur occupé `ms` millisecondes, comme sur un poste chargé. */
async function taperOccupe(page: Page, frame: Frame, touches: string[], ms = 250) {
  const occupe = frame.evaluate((duree) => {
    setTimeout(() => {
      const fin = performance.now() + duree;
      while (performance.now() < fin);
    }, 0);
  }, ms);
  await occupe;
  await Promise.all(touches.map((t) => page.keyboard.press(t)));
}

test.describe('Grolot : liste des fonctions', () => {
  test.describe.configure({ timeout: 240_000 });

  test('LIS-01 : une référence tapée vite puis Entrée valide la formule', async ({ page }) => {
    const frame = await ouvrir(page);
    const p = await point(page, frame, 1, 3);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('=A2*', { delay: 60 });
    await taperOccupe(page, frame, ['C', '2']);
    await page.waitForTimeout(300);
    expect(await listeOuverte(frame)).toBe(false);
    await page.keyboard.press('Enter');
    await page.waitForTimeout(400);
    expect(await caseD2(frame)).toEqual({ formule: 'A2*C2', saisie: false });
  });

  test('LIS-02 : la liste s’ouvre toujours sur un début de fonction, et Entrée y choisit', async ({ page }) => {
    const frame = await ouvrir(page);
    const p = await point(page, frame, 1, 3);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('=SU', { delay: 60 });
    await expect.poll(() => listeOuverte(frame)).toBe(true);
    await page.keyboard.type('M', { delay: 60 });
    await page.waitForTimeout(300);
    expect(await listeOuverte(frame)).toBe(true);
    await page.keyboard.press('Enter');
    await page.waitForTimeout(400);
    expect((await caseD2(frame)).saisie).toBe(true);
    const saisi: number[] = await frame.evaluate(() => (window as any).Asc.editor.wb.cellEditor.textRender.chars);
    expect(String.fromCharCode(...saisi)).toBe('=SUM(');
  });
});
