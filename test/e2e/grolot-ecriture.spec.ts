import type { Frame, Page } from '@playwright/test';
import { appliquer, envoyer, lier, ouvrir, recus, saisir, VALEURS, viderRecus, saisies } from './lib/grolot-hote';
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
  { op: 'feuille.creer', id: 'temp', nom: 'Temporaire', role: 'libre', position: 0 },
  { op: 'feuille.supprimer', feuille: 'temp' },
  { op: 'feuille.creer', id: 'chiffrage', nom: 'Chiffrage', role: 'chiffrage' },
  { op: 'lignes.inserer', feuille: 'chiffrage', position: 0, ids: ['x1'] },
  { op: 'colonnes.inserer', feuille: 'chiffrage', position: 0, ids: ['y1'] },
  { op: 'cellules.ecrire', feuille: 'chiffrage', cellules: [{ l: 'x1', c: 'y1', t: 'n', v: '7' }] },
  { op: 'feuille.modifier', feuille: 'metre', nom: 'Métré', volets: { l: 1 }, position: 1 },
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

const ecrire = (...cellules: unknown[]) => [{ op: 'cellules.ecrire', feuille: 'metre', cellules }];

/** Cases que l'écran renvoie à Grolot. */
const ecritures = async (page: Page) =>
  (await recus(page, 'sheet:changes'))
    .flatMap((m) => m.payload.operations)
    .filter((op) => op.op === 'cellules.ecrire')
    .flatMap((op) => op.cellules);

/** Éditeur qui annule sans le dire en refermant son action : toute la demande, comme en lecture, ou une seule case. */
const annulerEnRefermant = (frame: Frame, quoi: string) =>
  frame.evaluate((cible) => {
    const w = window as any;
    const api = w.Asc.editor;
    const fin = api.asc_endPaste;
    api.asc_endPaste = function (...args: unknown[]) {
      const resultat = fin.apply(this, args);
      if (cible === 'demande') this.asc_Undo();
      else this.wbModel.getActiveWs().getRange2(cible).setValue('Autre');
      return resultat;
    };
    w.__retablir = () => (api.asc_endPaste = fin);
  }, quoi);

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
    expect(attendu.map((f: any) => f.nom)).toEqual(['Chiffrage', 'Métré']);
    expect(attendu[1].cases.slice(0, 4)).toEqual([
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
    await saisir(page, frame, [2, 1], 'interdit');
    expect((await contenu(frame))[0].cases[2][1]).toBe('Peinture des murs');
    expect(await recus(page, 'sheet:changes')).toEqual([]);

    await envoyer(page, 'document:set-readonly', { readonly: false });
    await saisir(page, frame, [2, 3], '12');
    const ecrites = (await recus(page, 'sheet:changes'))
      .flatMap((m) => m.payload.operations)
      .filter((op) => op.op === 'cellules.ecrire');
    expect(ecrites).toMatchObject([{ cellules: [{ l: 'l2', c: 'c4', v: '12' }] }]);
  });

  test('ECR-03 : une valeur destinée à une case couverte par une fusion y arrive, sans toucher à la case visible', async ({
    page,
  }) => {
    const b64 = toBase64(buildXlsx({ rows: VALEURS, mergeRef: 'A3:B4' }));
    const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64 });
    await lier(page, frame);
    expect(await appliquer(page, ecrire({ l: 'l4', c: 'c2', t: 's', v: 'Couverte' }))).toBe('sheet:applied');
    const { cases } = (await contenu(frame))[0];
    expect([cases[2][0], cases[3][1]]).toEqual(['2', 'Couverte']);
  });

  test('ECR-04 : une demande que l’éditeur annule se dit, et la saisie qui suit part sur sa ligne', async ({
    page,
  }) => {
    const frame = await classeur(page);
    const avant = await contenu(frame);
    await annulerEnRefermant(frame, 'demande');
    const demandes = [
      ecrire({ l: 'l2', c: 'c2', t: 's', v: 'Neuf' }),
      INSERTION,
      // Une ligne remplacée, une colonne retirée, une feuille créée : chaque mouvement défait retrouve son identifiant.
      [
        { op: 'lignes.supprimer', feuille: 'metre', ids: ['l2'] },
        { op: 'lignes.inserer', feuille: 'metre', position: 1, ids: ['n2'] },
        { op: 'lignes.inserer', feuille: 'metre', position: 0, ids: ['n3', 'n4'] },
        { op: 'colonnes.supprimer', feuille: 'metre', ids: ['c1', 'c3'] },
        { op: 'feuille.creer', id: 'autre', nom: 'Autre', role: 'libre' },
      ],
    ];
    for (const demande of demandes) {
      expect(await appliquer(page, demande)).toBe('sheet:error');
      expect(await contenu(frame)).toEqual(avant);
    }
    await frame.evaluate(() => (window as any).__retablir());
    await viderRecus(page);
    await saisir(page, frame, [1, 3], '11');
    await saisir(page, frame, [2, 3], '12');
    expect(await ecritures(page)).toMatchObject([
      { l: 'l2', c: 'c4', v: '11' },
      { l: 'l3', c: 'c4', v: '12' },
    ]);
    const operations = (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
    expect(operations.filter((op) => /inserer|supprimer|creer/.test(op.op))).toEqual([]);
  });

  test('ECR-05 : après une demande en erreur, une annulation ne défait que la dernière saisie', async ({ page }) => {
    const frame = await classeur(page);
    expect(await appliquer(page, [null])).toBe('sheet:error');
    await saisir(page, frame, [1, 1], 'Première');
    await saisir(page, frame, [2, 1], 'Seconde');
    await frame.evaluate(() => (window as any).Asc.editor.asc_Undo());
    const lu = (await contenu(frame)).find((f: any) => f.cases[0][0] === 'N°');
    expect([lu.cases[1][1], lu.cases[2][1]]).toEqual(['Première', 'Plafonds']);
    const cellules = [{ l: 'l2', c: 'c2', t: 's', v: 'Neuf' }];
    expect(await appliquer(page, [{ op: 'cellules.ecrire', feuille: 'metre', cellules }])).toBe('sheet:applied');
  });

  test('ECR-06 : une seule case perdue sur toute une demande se dit', async ({ page }) => {
    const frame = await classeur(page);
    await annulerEnRefermant(frame, 'B3');
    const demande = ecrire(
      { l: 'l2', c: 'c2', t: 's', v: 'Gardée' },
      { l: 'l3', c: 'c2', t: 's', v: 'Perdue' },
      { l: 'l4', c: 'c2', t: 's', v: 'Gardée aussi' },
    );
    expect(await appliquer(page, demande)).toBe('sheet:error');
    await frame.evaluate(() => (window as any).__retablir());
    expect(await appliquer(page, demande)).toBe('sheet:applied');
    expect((await contenu(frame))[0].cases.slice(1, 4).map((ligne: string[]) => ligne[1])).toEqual([
      'Gardée',
      'Perdue',
      'Gardée aussi',
    ]);
  });

  for (const locale of ['fr-FR', 'en-US'])
    test.describe(`éditeur en ${locale}`, () => {
      test.use({ locale });
      test(`ECR-07 : chaque contenu garde son type : numéro d’article, nombre, formule, texte à la ligne (${locale})`, async ({
        page,
      }) => {
        const frame = await classeur(page);
        const textes = ['01', '1-2', '1/2', '1.10', '10%', '1E5', '=abc', "'Métré", 'deux\nlignes'];
        const position = 4;
        const ids = textes.map((_, i) => `t${i}`);
        const demande = [
          {
            op: 'lignes.inserer',
            feuille: 'metre',
            position,
            ids: [...ids, 'f1', 'f2', 'f3', 'f4', 'f5', 'f6', 'f7', 'f8', 'f9'],
          },
          { op: 'feuille.creer', id: 'liee', nom: 'Chiffrage d’essai', role: 'libre' },
          { op: 'lignes.inserer', feuille: 'liee', position: 0, ids: ['x1'] },
          { op: 'colonnes.inserer', feuille: 'liee', position: 0, ids: ['y1'] },
          ...ecrire(
            ...textes.map((v, i) => ({ l: `t${i}`, c: 'c2', t: 's', v, n: 'Une note', s: { b: true } })),
            { l: 'f1', c: 'c2', t: 'n', v: '', f: '=SUM(1.5,2)' },
            { l: 'f2', c: 'c2', t: 'n', v: '17.5' },
            // Colonne au format Texte du fichier de l'acheteur : la formule et le nombre se calculent quand même.
            { l: 'f4', c: 'c2', t: 'n', v: '', f: '=SUM(2,3)', s: { nf: '@' } },
            { l: 'f5', c: 'c2', t: 'n', v: '6', s: { nf: '@' } },
            // Vrai, faux et erreur écrits sans formule, par un poste d'une autre langue compris.
            { l: 'f6', c: 'c2', t: 'b', v: 'VRAI' },
            { l: 'f7', c: 'c2', t: 'b', v: 'FALSE' },
            { l: 'f8', c: 'c2', t: 'e', v: '#VALUE!' },
            { l: 'f9', c: 'c2', t: 'n', v: '', f: '=IF(ISERROR(B21),IF(B19,1,2),IF(B20,3,4))' },
            // Illisible par l'éditeur : la valeur calculée par Grolot reste, jamais la formule précédente.
            { l: 'f3', c: 'c2', t: 'n', v: '9', f: '=1+' },
          ),
          {
            op: 'cellules.ecrire',
            feuille: 'liee',
            cellules: [{ l: 'x1', c: 'y1', t: 'n', v: '', f: "='Frozen'!B14*2" }],
          },
        ];
        expect(await appliquer(page, demande)).toBe('sheet:applied');
        // Rejouée sur des cases déjà remplies, formule comprise.
        expect(await appliquer(page, ecrire({ l: 'f1', c: 'c2', t: 'n', v: '4', f: '=FOO(' }))).toBe('sheet:applied');
        expect(await appliquer(page, demande.slice(4))).toBe('sheet:applied');
        const lu = await frame.evaluate((debut) => {
          const [metre, liee] = (window as any).Asc.editor.wbModel.aWorksheets;
          const lire = (ws: any, r: number, c: number) => {
            let lue: unknown = null;
            ws.getCell3(r, c)._foreachNoEmpty(
              (cell: any) => (lue = [cell.getType(), String(cell.getValueWithoutFormat()), cell.getFormula()]),
            );
            return lue;
          };
          return [...Array.from({ length: 18 }, (_, i) => lire(metre, debut + i, 1)), lire(liee, 0, 0)];
        }, position);
        expect(lu).toEqual([
          ...textes.map((v) => [1, v, '']),
          [0, '3.5', 'SUM(1.5,2)'],
          [0, '17.5', ''],
          [0, '9', ''],
          [0, '5', 'SUM(2,3)'],
          [0, '6', ''],
          [2, locale === 'fr-FR' ? 'VRAI' : 'TRUE', ''],
          [2, locale === 'fr-FR' ? 'FAUX' : 'FALSE', ''],
          [3, '#VALUE!', ''],
          [0, '1', 'IF(ISERROR(B21),IF(B19,1,2),IF(B20,3,4))'],
          [0, '7', 'Frozen!B14*2'],
        ]);
        // Relu, rien n'en repart : l'écran et Grolot disent la même chose.
        await viderRecus(page);
        expect(await saisies(page)).toEqual([]);
      });
    });

  test('ECR-08 : sans classeur lié, une demande est refusée au lieu de répondre « appliqué »', async ({ page }) => {
    const frame = await ouvrir(page);
    expect(await appliquer(page, INSERTION)).toBe('sheet:error');
    await lier(page, frame);
    expect(await appliquer(page, INSERTION)).toBe('sheet:applied');
  });

  test('ECR-09 : un alignement que l’éditeur annule se dit, le suivant réussit', async ({ page }) => {
    const rows = VALEURS.map((ligne, r) => (r === 1 ? [...ligne.slice(0, 3), 'Ancien lot'] : ligne));
    const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64: toBase64(buildXlsx({ rows })) });
    await annulerEnRefermant(frame, 'demande');
    await lier(page, frame);
    await frame.evaluate(() => (window as any).__retablir());
    expect(await appliquer(page, INSERTION)).toBe('sheet:error');
    await lier(page, frame);
    expect((await contenu(frame))[0].cases[1][3]).toBe('Lot 1 – Peinture');
    expect(await appliquer(page, INSERTION)).toBe('sheet:applied');
  });

  test('ECR-10 : retirer l’en-tête d’un tableau Excel n’efface pas la ligne suivante', async ({ page }) => {
    const b64 = toBase64(buildXlsx({ rows: VALEURS, table: true }));
    const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64 });
    await lier(page, frame);
    // L'éditeur recopie les noms de colonnes sur la ligne suivante : la page relit la feuille.
    expect(await appliquer(page, [{ op: 'lignes.supprimer', feuille: 'metre', ids: ['l1'] }])).toBe('sheet:error');

    const rouvert = await ouvrir(page, { fileName: 'Classeur.xlsx', b64 });
    const nom = (await contenu(rouvert))[0].nom;
    const lignes = [1, 2, 3].map((ps, p) => ({ id: `l${ps + 1}`, p, ps, h: null, m: false }));
    const colonnes = [0, 1, 2, 3].map((p) => ({ id: `c${p + 1}`, p, ps: p, w: null, m: false }));
    const cellules = VALEURS.slice(1).flatMap((ligne, r) =>
      ligne.map((v, c) => ({ l: `l${r + 2}`, c: `c${c + 1}`, t: c ? 's' : 'n', v })),
    );
    const feuille = { id: 'metre', nom, position: 0, masquee: false, role: 'metre', lignes, colonnes, cellules };
    const instantane = { id: 'classeur', version: 2, feuilles: [feuille] };
    expect(((await envoyer(page, 'sheet:bind', { instantane })) as { type: string }).type).toBe('sheet:bound');
    expect((await contenu(rouvert))[0].cases.slice(0, 3).map((ligne: string[]) => ligne.slice(0, 4))).toEqual(
      VALEURS.slice(1),
    );
  });

  test('ECR-11 : une opération inconnue se dit ; ce qui vise une ligne ou une feuille retirée ici est laissé de côté', async ({
    page,
  }) => {
    const frame = await classeur(page);
    const avant = await contenu(frame);
    const neuf = ecrire({ l: 'l2', c: 'c2', t: 's', v: 'Neuf' });
    expect(await appliquer(page, [{ op: 'feuille.colorer', feuille: 'metre', couleur: 'FF0000' }])).toBe('sheet:error');
    expect(await contenu(frame)).toEqual(avant);
    const retirees = [
      ...ecrire({ l: 'partie', c: 'c2', t: 's', v: 'Perdu' }, { l: 'l3', c: 'partie', t: 's', v: 'Perdu' }),
      { op: 'cellules.ecrire', feuille: 'partie', cellules: [{ l: 'l2', c: 'c2', t: 's', v: 'Perdu' }] },
      { op: 'ligne.modifier', ligne: 'partie', hauteur: 40 },
      { op: 'lignes.supprimer', feuille: 'metre', ids: ['partie'] },
    ];
    expect(await appliquer(page, [...retirees, ...neuf])).toBe('sheet:applied');
    avant[0].cases[1][1] = 'Neuf';
    expect(await contenu(frame)).toEqual(avant);
  });
});
