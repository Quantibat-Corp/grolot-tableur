import type { Frame } from '@playwright/test';
import { envoyer, lier, ouvrir, point, recus, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/**
 * Changement venu de Grolot dans des feuilles en lecture (lecteur, traitement en cours) : il s'écrit, la barre
 * d'outils ne bouge pas et l'utilisateur ne peut toujours rien saisir.
 */

const INSERTION = {
  operations: [
    { op: 'lignes.inserer', feuille: 'metre', position: 1, ids: ['n1'] },
    { op: 'cellules.ecrire', feuille: 'metre', cellules: [{ l: 'n1', c: 'c2', t: 's', v: 'Ailleurs' }] },
  ],
};

const colonne = (frame: Frame, c: number) =>
  frame.evaluate((c) => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    return [0, 1, 2, 3, 4].map((r) => ws.getCell3(r, c).getValue());
  }, c);

/** Passages de la barre d'outils en lecture ou en écriture. */
const suivreLaBarre = (frame: Frame) =>
  frame.evaluate(() => {
    const w = window as any;
    w.__bascules = 0;
    let lecture = document.documentElement.classList.contains('readonly-chrome');
    new MutationObserver(() => {
      const maintenant = document.documentElement.classList.contains('readonly-chrome');
      if (maintenant !== lecture) w.__bascules += 1;
      lecture = maintenant;
    }).observe(document.documentElement, { attributes: true, attributeFilter: ['class'] });
  });

test.describe('Grolot : changement reçu dans des feuilles en lecture', () => {
  test.describe.configure({ timeout: 240_000 });

  test('LEC-01 : le changement s’écrit, la barre ne bouge pas, la saisie reste refusée', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await envoyer(page, 'document:set-readonly', { readonly: true });
    await suivreLaBarre(frame);

    expect(((await envoyer(page, 'sheet:apply', INSERTION)) as any).type).toBe('sheet:applied');

    expect(await colonne(frame, 1)).toEqual(['Désignation', 'Ailleurs', 'Peinture des murs', 'Plafonds', 'Boiseries']);
    expect(await frame.evaluate(() => (window as any).__bascules)).toBe(0);
    await viderRecus(page);
    const p = await point(page, frame, 2, 1);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('interdit');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(900);
    expect((await colonne(frame, 1))[2]).toBe('Peinture des murs');
    expect(await recus(page, 'sheet:changes')).toEqual([]);
  });

  test('LEC-02 : rouvertes, une saisie part sur la bonne ligne', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await envoyer(page, 'document:set-readonly', { readonly: true });
    await Promise.all([envoyer(page, 'sheet:apply', INSERTION), envoyer(page, 'sheet:apply', INSERTION)]);
    await envoyer(page, 'document:set-readonly', { readonly: false });
    await viderRecus(page);

    // La ligne saisie est celle que l'écran montre : « Peinture des murs », l2.
    expect((await colonne(frame, 1))[2]).toBe('Peinture des murs');
    const p = await point(page, frame, 2, 3);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('12');
    await page.keyboard.press('Enter');

    await expect
      .poll(async () =>
        (await recus(page, 'sheet:changes'))
          .flatMap((m) => m.payload.operations)
          .filter((op) => op.op === 'cellules.ecrire'),
      )
      .toMatchObject([{ cellules: [{ l: 'l2', c: 'c4', v: '12' }] }]);
  });
});
