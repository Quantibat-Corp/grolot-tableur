import type { Frame, Page } from '@playwright/test';
import { envoyer, FICHIER_VIDE, ouvrir, recus, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/**
 * Classeur sans cadre de l'acheteur rouvert depuis un fichier vide : seules les feuilles enregistrées restent, et la
 * feuille de ce fichier n'est jamais envoyée à Grolot.
 */

const feuille = (id: string, nom: string, position: number, extra: Record<string, unknown> = {}) => ({
  id,
  nom,
  position,
  masquee: false,
  role: 'libre',
  lignes: [{ id: `${id}-l`, p: 0, ps: null, h: null, m: false }],
  colonnes: [{ id: `${id}-c`, p: 0, ps: null, w: null, m: false }],
  cellules: [{ l: `${id}-l`, c: `${id}-c`, t: 's', v: nom }],
  ...extra,
});
const metre = (position: number, extra: Record<string, unknown> = {}) =>
  feuille('metre', 'Métré', position, { role: 'metre', ...extra });
const chiffrage = (position: number) => feuille('chiffrage', 'Chiffrage', position, { role: 'chiffrage' });
const VIDE = { lignes: [], colonnes: [], cellules: [] };

const noms = (frame: Frame): Promise<string[]> =>
  frame.evaluate(() => {
    const api = (window as any).Asc.editor;
    return Array.from({ length: api.asc_getWorksheetsCount() }, (_, i) => api.asc_getWorksheetName(i));
  });

/** Ouvre le fichier vide, le lie à ces feuilles et rend les opérations envoyées à Grolot, une saisie comprise. */
async function rouvrir(page: Page, feuilles: (depart: string) => unknown[]) {
  const frame = await ouvrir(page, FICHIER_VIDE);
  const depart = (await noms(frame))[0];
  await viderRecus(page);
  await envoyer(page, 'sheet:bind', { instantane: { id: 'classeur', version: 1, feuilles: feuilles(depart) } });
  await page.waitForTimeout(1500);
  const operations = (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
  return { frame, depart, montrees: await noms(frame), operations };
}

test.describe('Grolot : réouverture d’un classeur sans cadre', () => {
  test.describe.configure({ timeout: 240_000 });

  test('REO-01 : la feuille du fichier vide disparaît et n’est pas créée dans Grolot', async ({ page }) => {
    const { montrees, operations } = await rouvrir(page, () => [metre(0), chiffrage(1)]);
    expect(montrees).toEqual(['Métré', 'Chiffrage']);
    expect(operations).toEqual([]);
  });

  test('REO-02 : la feuille de départ enregistrée par erreur est retirée de Grolot', async ({ page }) => {
    const { montrees, operations } = await rouvrir(page, (depart) => [
      feuille('reste', depart, 0, VIDE),
      metre(1),
      chiffrage(2),
    ]);
    expect(montrees).toEqual(['Métré', 'Chiffrage']);
    expect(operations).toEqual([{ op: 'feuille.supprimer', feuille: 'reste', si_vide: true }]);
  });

  test('REO-03 : une feuille de ce nom qui sert reste', async ({ page }) => {
    const { depart, montrees, operations } = await rouvrir(page, (nom) => [feuille('libre', nom, 0), metre(1)]);
    expect(montrees).toEqual([depart, 'Métré']);
    expect(operations).toEqual([]);
  });

  test('REO-05 : annuler juste après l’ouverture ne ramène pas la feuille du fichier vide', async ({ page }) => {
    const { frame } = await rouvrir(page, () => [metre(0), chiffrage(1)]);
    await frame.evaluate(() => (window as any).Asc.editor.asc_Undo());
    await page.waitForTimeout(1500);
    expect(await noms(frame)).toEqual(['Métré', 'Chiffrage']);
    expect(await recus(page, 'sheet:changes')).toEqual([]);
  });

  test('REO-04 : une feuille vide d’un autre nom reste', async ({ page }) => {
    const { montrees, operations } = await rouvrir(page, () => [metre(0), feuille('notes', 'Notes', 1, VIDE)]);
    expect(montrees).toEqual(['Métré', 'Notes']);
    expect(operations).toEqual([]);
  });
});
