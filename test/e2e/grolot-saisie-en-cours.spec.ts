import type { Frame, Page } from '@playwright/test';
import { editeur, enregistrer, envoyer, lier, lierA, lire, ouvrir, point, recus, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx } from './lib/ooxml';

/**
 * Changement venu de Grolot pendant une saisie : la valeur validée juste avant part toujours, la case ouverte garde
 * sa frappe et sa ligne, et le changement s'applique une fois la case refermée.
 */

/** Cases écrites reçues par la page hôte : valeur par « ligne:colonne ». */
const ecrites = async (page: Page) =>
  Object.fromEntries(
    (await recus(page, 'sheet:changes'))
      .flatMap((m) => m.payload.operations)
      .filter((op) => op.op === 'cellules.ecrire')
      .flatMap((op) => op.cellules.map((c: any) => [`${c.l}:${c.c}`, c.v])),
  );

const enEdition = (frame: Frame) => frame.evaluate(() => Boolean((window as any).Asc.editor.isCellEdited));

/** 12 validé en D2 puis 34 en cours de frappe en D3, sans laisser partir l'envoi différé. */
async function saisir(page: Page, frame: Frame) {
  const p = await point(page, frame, 1, 3);
  await page.mouse.click(p.x, p.y);
  await page.keyboard.type('12');
  await page.keyboard.press('Enter');
  await page.keyboard.type('34');
  expect(await enEdition(frame)).toBe(true);
}

const INSERTION = {
  operations: [
    { op: 'lignes.inserer', feuille: 'metre', position: 1, ids: ['n1'] },
    { op: 'cellules.ecrire', feuille: 'metre', cellules: [{ l: 'n1', c: 'c2', t: 's', v: 'Ailleurs' }] },
  ],
};

const colonneD = (frame: Frame) =>
  frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    return [0, 1, 2, 3, 4].map((r) => ws.getCell3(r, 3).getValue());
  });

test.describe('Grolot : changement reçu pendant une saisie', () => {
  test.describe.configure({ timeout: 240_000 });

  test('SAI-01 : la saisie validée et la case ouverte partent, chacune sur sa ligne', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await saisir(page, frame);
    const reponse = envoyer(page, 'sheet:apply', INSERTION);
    await page.waitForTimeout(900);
    expect(await enEdition(frame)).toBe(true);
    await page.keyboard.type('5');
    await page.keyboard.press('Enter');
    expect(((await reponse) as any).type).toBe('sheet:applied');
    await expect.poll(() => ecrites(page)).toMatchObject({ 'l2:c4': '12', 'l3:c4': '345' });
    expect(await colonneD(frame)).toEqual(['Lot', '', '12', '345', 'Lot 2 – Sols']);
  });

  test('SAI-02 : une feuille affichée par Grolot n’efface pas la saisie en attente', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await saisir(page, frame);
    await envoyer(page, 'sheet:activate', { feuille: 'metre' });
    await page.keyboard.press('Enter');
    await expect.poll(() => ecrites(page)).toMatchObject({ 'l2:c4': '12', 'l3:c4': '34' });
  });

  test('SAI-03 : sheet:flush avec attente répond une fois la case refermée, saisie envoyée', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await saisir(page, frame);
    const reponse = envoyer(page, 'sheet:flush', { attendre: true });
    await page.waitForTimeout(600);
    expect(await recus(page, 'sheet:flushed')).toEqual([]);
    await page.keyboard.press('Enter');
    await reponse;
    expect(await ecrites(page)).toMatchObject({ 'l2:c4': '12', 'l3:c4': '34' });
  });

  test('SAI-11 : en quittant l’écran, la case ouverte est validée et tout part ; une formule fausse reste ouverte', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await saisir(page, frame);
    expect(((await envoyer(page, 'sheet:flush', { refermer: true })) as any).type).toBe('sheet:flushed');
    expect(await ecrites(page)).toMatchObject({ 'l2:c4': '12', 'l3:c4': '34' });
    expect(await enEdition(frame)).toBe(false);
    const p = await point(page, frame, 1, 3);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('=SUM(1;;');
    const reponse = envoyer(page, 'sheet:flush', { refermer: true }).then(
      () => 'rendue',
      () => 'page fermée',
    );
    expect(await Promise.race([reponse, page.waitForTimeout(2_500)])).toBeUndefined();
    expect(await ecrites(page)).toMatchObject({ 'l2:c4': '12' });
  });

  test('SAI-04 : une frappe longue, avec une pause, reste entière, dans sa case', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const p = await point(page, frame, 1, 3);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('X');
    const reponse = envoyer(page, 'sheet:apply', INSERTION);
    const texte = ' de peinture';
    await page.waitForTimeout(40_000);
    await page.keyboard.type(texte, { delay: 200 });
    await page.keyboard.press('Enter');
    expect(((await reponse) as any).type).toBe('sheet:applied');
    await expect.poll(() => ecrites(page)).toMatchObject({ 'l2:c4': `X${texte}` });
    expect((await colonneD(frame))[2]).toBe(`X${texte}`);
  });

  test('SAI-05 : une formule laissée ouverte n’est ni refermée ni perdue', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const p = await point(page, frame, 1, 3);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('=SUM(1,');
    expect(((await envoyer(page, 'sheet:apply', INSERTION)) as any).type).toBe('sheet:busy:error');
    expect(await enEdition(frame)).toBe(true);
    await page.keyboard.type('2)');
    await page.keyboard.press('Enter');
    expect(((await envoyer(page, 'sheet:apply', INSERTION)) as any).type).toBe('sheet:applied');
    expect((await colonneD(frame))[2]).toBe('3');
  });

  test('SAI-06 : deux feuilles du même nom, et une demande renouvelée ne double rien', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const creer = (id: string) => ({ operations: [{ op: 'feuille.creer', id, nom: 'Feuil9', role: 'libre' }] });
    expect(((await envoyer(page, 'sheet:apply', creer('ici'))) as any).type).toBe('sheet:applied');
    for (let i = 0; i < 2; i += 1)
      expect(((await envoyer(page, 'sheet:apply', creer('ailleurs'))) as any).type).toBe('sheet:applied');
    for (let i = 0; i < 2; i += 1) await envoyer(page, 'sheet:apply', INSERTION);
    const noms = await frame.evaluate(() =>
      (window as any).Asc.editor.wbModel.aWorksheets.map((ws: any) => ws.getName()),
    );
    expect(noms.filter((nom: string) => nom.startsWith('Feuil9')).sort()).toEqual(['Feuil9', 'Feuil9 (2)']);
    expect(
      await frame.evaluate(() => {
        const ws = (window as any).Asc.editor.wbModel.getActiveWs();
        return [0, 1, 2, 3, 4].filter((r) => ws.getCell3(r, 1).getValue() === 'Ailleurs').length;
      }),
    ).toBe(1);
  });

  test('SAI-07 : la sélection suit sa ligne quand Grolot en insère une avant elle', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const p = await point(page, frame, 1, 3);
    await page.mouse.click(p.x, p.y);
    await envoyer(page, 'sheet:apply', INSERTION);
    await page.keyboard.type('77');
    await page.keyboard.press('Enter');
    await expect.poll(() => ecrites(page)).toMatchObject({ 'l2:c4': '77' });
    expect(await colonneD(frame)).toEqual(['Lot', '', '77', 'Lot 1 – Peinture', 'Lot 2 – Sols']);
  });

  test('SAI-08 : sous la dernière ligne, la frappe n’écrase pas la ligne descendue', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const p = await point(page, frame, 4, 3);
    await page.mouse.click(p.x, p.y);
    const rang = () =>
      frame.evaluate(() => (window as any).Asc.editor.wbModel.getActiveWs().selectionRange.activeCell.row);
    const avant = await rang();
    await envoyer(page, 'sheet:apply', INSERTION);
    expect(await rang()).toBe(avant + 1);
  });

  test('SAI-09 : un autre classeur ouvert pendant une saisie se lie aussitôt et envoie ses saisies', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await saisir(page, frame);
    const abandonnee = envoyer(page, 'sheet:apply', INSERTION);
    await page.waitForTimeout(300);
    const rows = [['Désignation'], ['Sols']];
    const bytes = [...buildXlsx({ rows })];
    await page.evaluate(
      (contenu) => (window as any).__envoyer('document:open', { fileName: 'B.xlsx', bytes: new Uint8Array(contenu) }),
      bytes,
    );
    const debut = Date.now();
    const feuilles = await enregistrer(page);
    expect((await lierA(page, feuilles)).type).toBe('sheet:bound');
    expect(((await abandonnee) as any).type).toBe('sheet:busy:error');
    expect(Date.now() - debut).toBeLessThan(20_000);
    await viderRecus(page);
    const neuve = editeur(page);
    const p = await point(page, neuve, 1, 0);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('Parquet');
    await page.keyboard.press('Enter');
    const [l, c] = [feuilles[0].lignes[1].id, feuilles[0].colonnes[0].id];
    await expect.poll(() => ecrites(page)).toEqual({ [`${l}:${c}`]: 'Parquet' });
    expect((await lire(neuve, 'A1:A2')).flat()).toEqual(['Désignation', 'Parquet']);
  });

  test('SAI-10 : une ligne insérée pendant le chargement d’une police neuve part à Grolot', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await viderRecus(page);
    // Le geste de l'utilisateur dès que l'éditeur rend la main après avoir demandé la police.
    await frame.evaluate(() => {
      const { Asc, AscCommon } = window as any;
      const chargeur = AscCommon.g_font_loader;
      const geste = () => {
        for (const [nom, methode] of Object.entries(demandes)) chargeur[nom] = methode;
        Asc.editor.wb.getWorksheet().setSelection(new Asc.Range(0, 2, AscCommon.gc_nMaxCol0, 2));
        Asc.editor.asc_insertCells(Asc.c_oAscInsertOptions.InsertRows);
      };
      const demandes: Record<string, any> = {};
      for (const nom of ['LoadFonts', 'LoadDocumentFonts2']) {
        const methode = chargeur[nom];
        demandes[nom] = methode;
        chargeur[nom] = function (this: any, polices: any, ...reste: unknown[]) {
          const neuve = JSON.stringify(polices, (cle, valeur) =>
            cle === '' || typeof valeur !== 'object' ? valeur : valeur?.name,
          );
          methode.call(this, polices, ...reste);
          if (neuve.includes('Georgia')) setTimeout(geste, 5);
        };
      }
    });
    const cellules = [{ l: 'l2', c: 'c2', t: 's', v: 'Murs', s: { fn: 'Georgia' } }];
    const reponse = await envoyer(page, 'sheet:apply', {
      operations: [{ op: 'cellules.ecrire', feuille: 'metre', cellules }],
    });
    expect((reponse as any).type).toBe('sheet:applied');
    await expect
      .poll(async () =>
        (await recus(page, 'sheet:changes'))
          .flatMap((m) => m.payload.operations)
          .filter((op) => op.op === 'lignes.inserer')
          .map(({ position }) => position),
      )
      .toEqual([2]);
    expect(await colonneD(frame)).toEqual(['Lot', 'Lot 1 – Peinture', '', 'Lot 1 – Peinture', 'Lot 2 – Sols']);
  });
});
