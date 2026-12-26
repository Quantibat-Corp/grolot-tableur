import type { Frame, Page } from '@playwright/test';
import { envoyer, lier, ouvrir, point, recus, VALEURS, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx, toBase64 } from './lib/ooxml';

/**
 * Changement venu de Grolot dans des feuilles que l'éditeur refuse d'écrire : en lecture (lecteur, traitement en
 * cours) ou verrouillées par l'acheteur. Il s'écrit comme dans des feuilles libres, l'utilisateur reste bloqué, et un
 * refus d'une autre cause se dit au lieu de répondre « appliqué ».
 */

/** Toutes les familles d'opérations de Grolot, en une demande. */
const OPERATIONS = [
  { op: 'lignes.inserer', feuille: 'metre', position: 1, ids: ['n1'] },
  { op: 'colonnes.inserer', feuille: 'metre', position: 4, ids: ['k1'] },
  {
    op: 'cellules.ecrire',
    feuille: 'metre',
    cellules: [
      { l: 'n1', c: 'c2', t: 's', v: 'Ailleurs', s: { b: true }, n: 'Une note' },
      { l: 'l2', c: 'k1', t: 'n', v: '12.5' },
      { l: 'l3', c: 'k1', t: 'n', v: '2' },
      { l: 'l4', c: 'k1', t: 'n', v: '25', f: '=E3*E4' },
    ],
  },
  { op: 'lignes.supprimer', feuille: 'metre', ids: ['l1'] },
  { op: 'colonnes.supprimer', feuille: 'metre', ids: ['c3'] },
  { op: 'ligne.modifier', ligne: 'l2', hauteur: 40 },
  { op: 'ligne.modifier', ligne: 'l4', masquee: true },
  { op: 'feuille.creer', id: 'temp', nom: 'Temporaire', role: 'libre' },
  { op: 'feuille.supprimer', feuille: 'temp' },
  { op: 'feuille.creer', id: 'chiffrage', nom: 'Chiffrage', role: 'chiffrage' },
  { op: 'lignes.inserer', feuille: 'chiffrage', position: 0, ids: ['x1'] },
  { op: 'colonnes.inserer', feuille: 'chiffrage', position: 0, ids: ['y1'] },
  { op: 'cellules.ecrire', feuille: 'chiffrage', cellules: [{ l: 'x1', c: 'y1', t: 'n', v: '7' }] },
  { op: 'feuille.modifier', feuille: 'metre', nom: 'Métré', volets: { l: 1 } },
];
const INSERTION = OPERATIONS.slice(0, 1);

type Protection = NonNullable<Parameters<typeof buildXlsx>[0]['protect']>;

/** Classeur lié, dont le fichier porte une valeur que Grolot a changée depuis. */
async function classeur(page: Page, protect?: Protection): Promise<Frame> {
  const rows = VALEURS.map((ligne, r) => (r === 1 ? [...ligne.slice(0, 3), 'Ancien lot'] : ligne));
  const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64: toBase64(buildXlsx({ rows, protect })) });
  await lier(page, frame);
  return frame;
}

const contenu = (frame: Frame) =>
  frame.evaluate(() =>
    (window as any).Asc.editor.wbModel.aWorksheets.map((ws: any) => ({
      nom: ws.getName(),
      cases: [0, 1, 2, 3, 4].map((r) => [0, 1, 2, 3, 4].map((c) => ws.getCell3(r, c).getValue())),
      masquees: [0, 1, 2, 3, 4].map((r) => Boolean(ws.getRowHidden(r))),
      hauteur: Math.round(ws.getRowHeight(1)),
      notes: ws.aComments.length,
      volets: Boolean(ws.getSheetView().pane),
    })),
  );

const protections = (frame: Frame) =>
  frame.evaluate(() => {
    const api = (window as any).Asc.editor;
    return { feuille: Boolean(api.asc_isProtectedSheet()), classeur: Boolean(api.asc_isProtectedWorkbook()) };
  });

const appliquer = async (page: Page, operations: unknown[]) =>
  ((await envoyer(page, 'sheet:apply', { operations })) as { type: string }).type;

async function saisir(page: Page, frame: Frame, ligne: number, colonne: number, texte: string) {
  const p = await point(page, frame, ligne, colonne);
  await page.mouse.click(p.x, p.y);
  await page.keyboard.type(texte);
  await page.keyboard.press('Enter');
  await page.waitForTimeout(900);
}

/** Passages de la barre d'outils en lecture ou en écriture. */
const suivreLaBarre = (frame: Frame) =>
  frame.evaluate(() => {
    const w = window as any;
    const enLecture = () => document.documentElement.classList.contains('readonly-chrome');
    let lecture = enLecture();
    w.__bascules = 0;
    new MutationObserver(() => {
      if (enLecture() !== lecture) w.__bascules += 1;
      lecture = enLecture();
    }).observe(document.documentElement, { attributes: true, attributeFilter: ['class'] });
  });

test.describe('Grolot : changement reçu dans des feuilles que l’éditeur refuse d’écrire', () => {
  test.describe.configure({ timeout: 240_000 });

  test('ECR-01 : en lecture ou verrouillées par l’acheteur, le résultat est celui de feuilles libres', async ({
    page,
  }) => {
    const libre = await classeur(page);
    expect(await appliquer(page, OPERATIONS)).toBe('sheet:applied');
    const attendu = await contenu(libre);
    expect(attendu.map((f: any) => f.nom)).toEqual(['Métré', 'Chiffrage']);
    expect(attendu[0].cases.slice(0, 4)).toEqual([
      ['', 'Ailleurs', '', '', ''],
      ['1', 'Peinture des murs', 'Lot 1 – Peinture', '12.5', ''],
      ['2', 'Plafonds', 'Lot 1 – Peinture', '2', ''],
      ['3', 'Boiseries', 'Lot 2 – Sols', '25', ''],
    ]);

    for (const obstacle of ['lecture', 'sheet', 'workbook'] as const) {
      const frame = await classeur(page, obstacle === 'lecture' ? undefined : obstacle);
      if (obstacle === 'lecture') await envoyer(page, 'document:set-readonly', { readonly: true });
      const avant = await protections(frame);
      expect(await appliquer(page, OPERATIONS), obstacle).toBe('sheet:applied');
      expect(await contenu(frame), obstacle).toEqual(attendu);
      expect(await protections(frame), obstacle).toEqual(avant);
      expect(avant, obstacle).toEqual({ feuille: obstacle === 'sheet', classeur: obstacle === 'workbook' });
    }
  });

  test('ECR-02 : en lecture, la barre ne bouge pas et la saisie reste refusée ; rouverte, elle part sur sa ligne', async ({
    page,
  }) => {
    const frame = await classeur(page);
    await envoyer(page, 'document:set-readonly', { readonly: true });
    await suivreLaBarre(frame);
    await Promise.all([appliquer(page, INSERTION), appliquer(page, INSERTION)]);
    expect(await frame.evaluate(() => (window as any).__bascules)).toBe(0);
    await viderRecus(page);
    await saisir(page, frame, 2, 1, 'interdit');
    expect((await contenu(frame))[0].cases[2][1]).toBe('Peinture des murs');
    expect(await recus(page, 'sheet:changes')).toEqual([]);

    await envoyer(page, 'document:set-readonly', { readonly: false });
    await saisir(page, frame, 2, 3, '12');
    const ecrites = (await recus(page, 'sheet:changes'))
      .flatMap((m) => m.payload.operations)
      .filter((op) => op.op === 'cellules.ecrire');
    expect(ecrites).toMatchObject([{ cellules: [{ l: 'l2', c: 'c4', v: '12' }] }]);
  });

  test('ECR-03 : une valeur destinée à une case couverte par une fusion n’écrase pas la case visible', async ({
    page,
  }) => {
    const b64 = toBase64(buildXlsx({ rows: VALEURS, mergeRef: 'A3:B4' }));
    const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64 });
    await lier(page, frame);
    const cellules = [{ l: 'l4', c: 'c2', t: 's', v: 'Couverte' }];
    expect(await appliquer(page, [{ op: 'cellules.ecrire', feuille: 'metre', cellules }])).toBe('sheet:applied');
    expect((await contenu(frame))[0].cases[2][0]).toBe('2');
  });

  test('ECR-04 : un refus d’une cause inconnue se dit, et rien ne part sur une mauvaise ligne', async ({ page }) => {
    const frame = await classeur(page);
    // Éditeur qui annule tout à la fin d'une écriture sans le dire, comme il le fait en lecture.
    await frame.evaluate(() => {
      const w = window as any;
      const fin = w.Asc.editor.asc_endPaste;
      w.Asc.editor.asc_endPaste = function (...args: unknown[]) {
        const resultat = fin.apply(this, args);
        this.asc_Undo();
        return resultat;
      };
      w.__retablir = () => (w.Asc.editor.asc_endPaste = fin);
    });
    const valeur = [{ op: 'cellules.ecrire', feuille: 'metre', cellules: [{ l: 'l2', c: 'c2', t: 's', v: 'Neuf' }] }];
    expect(await appliquer(page, valeur)).toBe('sheet:error');
    expect(await appliquer(page, INSERTION)).toBe('sheet:error');
    await frame.evaluate(() => (window as any).__retablir());
    await viderRecus(page);
    await saisir(page, frame, 2, 3, '12');
    expect(await recus(page, 'sheet:changes')).toEqual([]);
  });

  test('ECR-05 : après une demande en erreur, une annulation ne défait que la dernière saisie', async ({ page }) => {
    const frame = await classeur(page);
    expect(await appliquer(page, [null])).toBe('sheet:error');
    await saisir(page, frame, 1, 1, 'Première');
    await saisir(page, frame, 2, 1, 'Seconde');
    await frame.evaluate(() => (window as any).Asc.editor.asc_Undo());
    const lu = (await contenu(frame)).find((f: any) => f.cases[0][0] === 'N°');
    expect([lu.cases[1][1], lu.cases[2][1]]).toEqual(['Première', 'Plafonds']);
    const cellules = [{ l: 'l2', c: 'c2', t: 's', v: 'Neuf' }];
    expect(await appliquer(page, [{ op: 'cellules.ecrire', feuille: 'metre', cellules }])).toBe('sheet:applied');
  });
});
