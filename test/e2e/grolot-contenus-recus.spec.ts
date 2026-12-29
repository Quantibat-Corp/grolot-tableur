import type { Frame, Page } from '@playwright/test';
import {
  appliquer,
  envoyees,
  feuilleNeuve,
  FICHIER_VIDE,
  lierA,
  lire,
  ouvrir,
  point,
  saisir,
  viderRecus,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/** Ctrl+Z et Ctrl+Y sur un geste plus ancien que ce qu'un autre a écrit au même endroit : l'autre garde ce qu'il a écrit. */

const TEXTES = ['un', 'deux', 'trois', 'quatre', 'cinq', 'six'];

const feuille = () => ({
  id: 'u',
  nom: 'Un',
  position: 0,
  masquee: false,
  role: 'libre',
  lignes: Array.from({ length: 9 }, (_, p) => ({ id: `l${p + 1}`, p, ps: null, h: null, m: false })),
  colonnes: [1, 2, 3, 4].map((p) => ({ id: `c${p}`, p: p - 1, ps: null, w: null, m: false })),
  cellules: TEXTES.map((v, r) => ({ l: `l${r + 1}`, c: 'c1', t: 's', v })),
});

const ecrire = (l: string, c: string, contenu: object) => ({
  op: 'cellules.ecrire',
  feuille: 'u',
  cellules: [{ l, c, t: 's', v: '', ...contenu }],
});

/** Ce que l'écran envoie depuis le dernier relevé : « ligne colonne : contenu », ou l'opération. */
async function partis(page: Page): Promise<string[]> {
  const operations = await envoyees(page);
  await viderRecus(page);
  return operations.flatMap(({ op, cellules, ...reste }) =>
    cellules
      ? cellules.map(({ l, c, v, f, s }: any) => `${l}${c}:${f ?? v}${s ? JSON.stringify(s) : ''}`)
      : [op, ...(reste.ids ?? [])].join(' '),
  );
}

const jouer = async (page: Page, touches: string) => {
  await page.keyboard.press(touches);
  await page.waitForTimeout(700);
};
const defaire = (page: Page) => jouer(page, 'ControlOrMeta+z');
const refaire = (page: Page) => jouer(page, 'ControlOrMeta+Shift+z');

const choisir = async (page: Page, frame: Frame, r1: number, c1: number, r2 = r1, c2 = c1) => {
  const { x, y } = await point(page, frame, r1, c1);
  await page.mouse.click(x, y);
  await frame.evaluate(
    ([l1, k1, l2, k2]) => {
      const { Asc } = window as any;
      Asc.editor.wb.getWorksheet().setSelection(new Asc.Range(k1, l1, k2, l2));
    },
    [r1, c1, r2, c2],
  );
  await page.waitForTimeout(150);
};

const annulables = (frame: Frame): Promise<boolean[]> =>
  frame.evaluate(() => {
    const historique = (window as any).AscCommon.History;
    return [historique.Can_Undo(), historique.Can_Redo()];
  });

const editer = (frame: Frame, geste: string) =>
  frame.evaluate((nom) => {
    const { Asc } = window as any;
    const api = Asc.editor;
    const gestes: Record<string, () => void> = {
      gras: () => api.asc_setCellBold(true),
      fusion: () => api.asc_mergeCells(Asc.c_oAscMergeOptions.Merge),
      ligne: () => api.asc_insertCells(Asc.c_oAscInsertOptions.InsertRows),
      colonne: () => api.asc_insertCells(Asc.c_oAscInsertOptions.InsertColumns),
      cases: () => api.asc_insertCells(Asc.c_oAscInsertOptions.InsertCellsAndShiftDown),
      tri: () => api.asc_sortColFilter(Asc.c_oAscSortOptions.Descending),
      large: () => api.asc_setColumnWidth(30),
      sansLigne: () => api.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteRows),
      sansColonne: () => api.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteColumns),
      sansFeuille: () => api.asc_deleteWorksheet([api.wbModel.getActive()]),
    };
    gestes[nom]();
  }, geste);

test.describe('Grolot : Ctrl+Z et ce qu’un autre a écrit', () => {
  test.describe.configure({ timeout: 120_000 });
  let frame: Frame;

  test.beforeEach(async ({ page, l0 }) => {
    l0.allowConsole(/Blocked script execution/);
    frame = await ouvrir(page, FICHIER_VIDE);
    expect((await lierA(page, [feuille()])).type).toBe('sheet:bound');
    await partis(page);
  });

  test('ANN-13 : une saisie, défaite puis refaite', async ({ page }) => {
    await saisir(page, frame, [0, 0], 'ici');
    await saisir(page, frame, [1, 0], 'ici aussi');
    expect(await partis(page)).toEqual(['l1c1:ici', 'l2c1:ici aussi']);
    expect(await appliquer(page, [ecrire('l1', 'c1', { v: 'ailleurs' })], 'ailleurs')).toBe('sheet:applied');
    await defaire(page);
    expect(await partis(page)).toEqual(['l2c1:deux']);
    await defaire(page);
    expect(await lire(frame, 'A1:A2')).toEqual([['ailleurs'], ['deux']]);
    await refaire(page);
    await refaire(page);
    expect(await partis(page)).toEqual(['l2c1:ici aussi']);
    expect(await lire(frame, 'A1:A2')).toEqual([['ailleurs'], ['ici aussi']]);
    // Une saisie faite par-dessus se défait : elle rend ce que l'autre avait écrit.
    await saisir(page, frame, [0, 0], 'par-dessus');
    await defaire(page);
    expect(await lire(frame, 'A1:A2')).toEqual([['ailleurs'], ['ici aussi']]);
  });

  test('ANN-14 : un effacement, une recopie et une fusion ne reprennent que les cases que personne n’a changées', async ({
    page,
  }) => {
    await choisir(page, frame, 0, 0, 2, 0);
    await jouer(page, 'Delete');
    await choisir(page, frame, 3, 0, 5, 0);
    await jouer(page, 'ControlOrMeta+d');
    await choisir(page, frame, 6, 0, 6, 2);
    await editer(frame, 'fusion');
    await partis(page);
    const recu = [
      ecrire('l2', 'c1', { v: 'deux bis' }),
      ecrire('l5', 'c1', { v: '=A1', f: '=A1&"x"' }),
      ecrire('l7', 'c1', { v: 'sept' }),
    ];
    expect(await appliquer(page, recu, 'ailleurs')).toBe('sheet:applied');
    await partis(page);
    for (let i = 0; i < 3; i += 1) await defaire(page);
    expect((await lire(frame, 'A1:A7')).flat()).toEqual(['un', 'deux bis', 'trois', 'quatre', 'unx', 'six', 'sept']);
    const envoi = await partis(page);
    expect(envoi.filter((e) => /l2c1|l5c1:(?!1?x|un)|l7c1/.test(e))).toEqual([]);
    for (let i = 0; i < 3; i += 1) await refaire(page);
    expect((await lire(frame, 'A1:A7')).flat()).toEqual(['', 'deux bis', '', 'quatre', 'x', 'quatre', 'sept']);
  });

  test('ANN-15 : le gras se retire, la valeur écrite ailleurs reste ; et l’inverse', async ({ page }) => {
    await choisir(page, frame, 0, 0);
    await editer(frame, 'gras');
    await saisir(page, frame, [1, 0], 'ici');
    await partis(page);
    const recu = [
      ecrire('l1', 'c1', { v: 'ailleurs', s: { b: true } }),
      ecrire('l2', 'c1', { v: 'ici', s: { fill: 'FFFF00' } }),
    ];
    expect(await appliquer(page, recu, 'ailleurs')).toBe('sheet:applied');
    await defaire(page);
    await defaire(page);
    expect(await partis(page)).toEqual(['l2c1:deux{"fill":"FFFF00"}', 'l1c1:ailleurs{}']);
    expect(await lire(frame, 'A1:A2')).toEqual([['ailleurs'], ['deux']]);
  });

  test('ANN-16 : la réponse de Grolot à la saisie d’ici ne l’empêche pas de se défaire', async ({ page }) => {
    await saisir(page, frame, [0, 0], 'M2');
    await partis(page);
    expect(await appliquer(page, [ecrire('l1', 'c1', { v: 'm2' })])).toBe('sheet:applied');
    await defaire(page);
    expect(await partis(page)).toEqual(['l1c1:un']);
  });

  test('ANN-17 : une saisie remise par-dessus ce qu’un autre a écrit se défait en le lui rendant', async ({ page }) => {
    await saisir(page, frame, [0, 0], 'ici');
    await partis(page);
    expect(await appliquer(page, [ecrire('l1', 'c1', { v: 'ailleurs' })], 'ailleurs')).toBe('sheet:applied');
    expect(await appliquer(page, [ecrire('l1', 'c1', { v: 'ici' })], 'remise')).toBe('sheet:applied');
    expect(await partis(page)).toEqual([]);
    await defaire(page);
    expect(await partis(page)).toEqual(['l1c1:ailleurs']);
    await refaire(page);
    expect(await partis(page)).toEqual(['l1c1:ici']);
  });

  for (const [titre, geste, plage, recue] of [
    ['une ligne insérée', 'ligne', [2, 0], () => ({ op: 'lignes.inserer' })],
    ['une colonne insérée', 'colonne', [0, 1], () => ({ op: 'colonnes.inserer' })],
  ] as const)
    test(`ANN-18 : ${titre} ici, remplie ailleurs, ne se défait plus`, async ({ page }) => {
      await saisir(page, frame, [7, 0], 'avant');
      await partis(page);
      await choisir(page, frame, plage[0], plage[1]);
      await editer(frame, geste);
      await page.waitForTimeout(700);
      const [insertion] = (await envoyees(page)).filter(({ op }) => op === recue().op);
      const [l, c] = geste === 'ligne' ? [insertion.ids[0], 'c1'] : ['l1', insertion.ids[0]];
      await viderRecus(page);
      expect(await appliquer(page, [ecrire(l, c, { v: 'ailleurs' })], 'ailleurs')).toBe('sheet:applied');
      const ecran = await lire(frame, 'A1:D9');
      expect(ecran.flat()).toContain('ailleurs');
      await defaire(page);
      expect(await lire(frame, 'A1:D9')).toEqual(ecran);
      expect(await partis(page)).toEqual([]);
      expect(await annulables(frame)).toEqual([false, false]);
      await saisir(page, frame, [8, 1], 'ensuite');
      await defaire(page);
      expect(await lire(frame, 'A1:D9')).toEqual(ecran);
    });

  test('ANN-18 : une ligne ajoutée par la page et remplie ailleurs ne se défait plus ; vide, elle se défait', async ({
    page,
  }) => {
    const ajouter = (id: string) =>
      appliquer(page, [{ op: 'lignes.inserer', feuille: 'u', position: 1, ids: [id], decaler: true }]);
    expect(await ajouter('n1')).toBe('sheet:applied');
    await defaire(page);
    expect(await partis(page)).toEqual(['lignes.supprimer n1']);
    expect(await ajouter('n2')).toBe('sheet:applied');
    expect(await appliquer(page, [ecrire('n2', 'c1', { v: 'ailleurs' })], 'ailleurs')).toBe('sheet:applied');
    await defaire(page);
    expect((await lire(frame, 'A1:A3')).flat()).toEqual(['un', 'ailleurs', 'deux']);
    expect(await partis(page)).toEqual([]);
  });

  test('ANN-17 : l’autre écrit à son tour ce que j’ai remis : rien ne se défait plus dans la case', async ({
    page,
  }) => {
    await saisir(page, frame, [0, 0], 'ici');
    await partis(page);
    const recevoir = (v: string, origine: 'ailleurs' | 'remise') =>
      appliquer(page, [ecrire('l1', 'c1', { v })], origine);
    await recevoir('ailleurs', 'ailleurs');
    await recevoir('ici', 'remise');
    await recevoir('ici', 'ailleurs');
    await defaire(page);
    expect(await partis(page)).toEqual([]);
    expect(await lire(frame, 'A1:A1')).toEqual([['ici']]);
  });

  test('ANN-19 : une ligne insérée ici se défait quand l’autre a écrit ailleurs, et son texte reste sur sa ligne', async ({
    page,
  }) => {
    await saisir(page, frame, [4, 0], 'ici');
    await choisir(page, frame, 2, 0);
    await editer(frame, 'ligne');
    await page.waitForTimeout(700);
    await partis(page);
    expect(await appliquer(page, [ecrire('l5', 'c1', { v: 'ailleurs' })], 'ailleurs')).toBe('sheet:applied');
    await defaire(page);
    await defaire(page);
    expect((await lire(frame, 'A1:A6')).flat()).toEqual(['un', 'deux', 'trois', 'quatre', 'ailleurs', 'six']);
    await refaire(page);
    await refaire(page);
    expect((await lire(frame, 'A1:A7')).flat()).toEqual(['un', 'deux', '', 'trois', 'quatre', 'ailleurs', 'six']);
    expect((await partis(page)).filter((e) => e.startsWith('l5'))).toEqual([]);
  });

  for (const [titre, geste, plage] of [
    ['des cases insérées', 'cases', [1, 0, 1, 0]],
    ['un tri', 'tri', [0, 0, 5, 0]],
  ] as const)
    test(`ANN-20 : ${titre} : un texte reçu parmi les cases déplacées arrête Ctrl+Z, ailleurs non`, async ({
      page,
    }) => {
      const [r1, c1, r2, c2] = plage;
      await choisir(page, frame, r1, c1, r2, c2);
      await editer(frame, geste);
      await page.waitForTimeout(700);
      const deplaces = (await lire(frame, 'A1:A7')).flat();
      expect(deplaces).not.toEqual([...TEXTES, '']);
      await partis(page);
      expect(await appliquer(page, [ecrire('l3', 'c2', { v: 'voisin' })], 'ailleurs')).toBe('sheet:applied');
      await defaire(page);
      expect((await lire(frame, 'A1:B7')).map((l) => l.join())).toEqual([
        'un,',
        'deux,',
        'trois,voisin',
        'quatre,',
        'cinq,',
        'six,',
        ',',
      ]);
      await refaire(page);
      expect((await lire(frame, 'A1:A7')).flat()).toEqual(deplaces);
      await partis(page);
      expect(await appliquer(page, [ecrire('l3', 'c1', { v: 'reçu' })], 'ailleurs')).toBe('sheet:applied');
      const ecran = await lire(frame, 'A1:B7');
      await defaire(page);
      expect(await lire(frame, 'A1:B7')).toEqual(ecran);
      expect(await partis(page)).toEqual([]);
    });

  test('ANN-22 : un couper-coller se défait tant que personne n’a écrit au départ ni à l’arrivée', async ({ page }) => {
    const deplacer = async () => {
      await choisir(page, frame, 1, 0, 2, 0);
      await jouer(page, 'ControlOrMeta+x');
      await choisir(page, frame, 6, 2);
      await jouer(page, 'ControlOrMeta+v');
      await partis(page);
    };
    const depart = await lire(frame, 'A1:C9');
    await deplacer();
    expect(await appliquer(page, [ecrire('l4', 'c3', { v: 'voisin' })], 'ailleurs')).toBe('sheet:applied');
    await defaire(page);
    depart[3][2] = 'voisin';
    expect(await lire(frame, 'A1:C9')).toEqual(depart);
    for (const [l, c] of [
      ['l2', 'c1'],
      ['l8', 'c3'],
    ]) {
      await deplacer();
      expect(await appliquer(page, [ecrire(l, c, { v: `reçu ${l}` })], 'ailleurs')).toBe('sheet:applied');
      const ecran = await lire(frame, 'A1:C9');
      expect(ecran.flat()).toContain(`reçu ${l}`);
      await defaire(page);
      expect(await lire(frame, 'A1:C9')).toEqual(ecran);
      expect(await partis(page)).toEqual([]);
    }
  });

  test('ANN-23 : une feuille créée ici et remplie ailleurs ne disparaît pas par Ctrl+Z', async ({ page }) => {
    await frame.evaluate(() => (window as any).Asc.editor.asc_addWorksheet('Neuve'));
    await page.waitForTimeout(300);
    for (const cadre of page.frames()) {
      const nom = cadre.locator('#grolot-nom-feuille input');
      if (await nom.count()) await nom.fill('Neuve').then(() => nom.press('Enter'));
    }
    await page.waitForTimeout(700);
    const creation = (await envoyees(page)).find(({ op }) => op === 'feuille.creer');
    await viderRecus(page);
    const lignes = [
      { op: 'lignes.inserer', feuille: creation.id, position: 0, ids: ['n1'] },
      { op: 'colonnes.inserer', feuille: creation.id, position: 0, ids: ['k1'] },
      { ...ecrire('n1', 'k1', { v: 'ailleurs' }), feuille: creation.id },
    ];
    expect(await appliquer(page, lignes, 'ailleurs')).toBe('sheet:applied');
    await partis(page);
    await defaire(page);
    expect((await partis(page)).filter((e) => e.startsWith('feuille'))).toEqual([]);
    expect(await lire(frame, 'A1:A1', 'Neuve')).toEqual([['ailleurs']]);
  });

  test('ANN-21 : une largeur changée ailleurs après la mienne ne se perd pas ; après de simples saisies, elles se défont', async ({
    page,
  }) => {
    await saisir(page, frame, [0, 0], 'ici');
    await partis(page);
    const large = (largeur: number) => [{ op: 'colonne.modifier', colonne: 'c2', largeur }];
    expect(await appliquer(page, large(20), 'ailleurs')).toBe('sheet:applied');
    await defaire(page);
    expect(await partis(page)).toEqual(['l1c1:un']);
    await choisir(page, frame, 0, 1);
    await editer(frame, 'large');
    expect(await partis(page)).toEqual(['colonne.modifier']);
    expect(await appliquer(page, large(40), 'ailleurs')).toBe('sheet:applied');
    await defaire(page);
    expect(await partis(page)).toEqual([]);
  });

  for (const [titre, gestes] of [
    ['la ligne', ['sansLigne']],
    ['la colonne', ['sansColonne']],
    ['la feuille', ['sansFeuille']],
    ['la ligne, puis la colonne', ['sansLigne', 'sansColonne']],
  ] as const)
    for (const [allure, attente, pause] of [
      ['posément', 700, 700],
      ['puis Ctrl+Z d’un trait', 700, 0],
      ['tout d’un trait', 0, 0],
    ] as const)
      test(`ANN-24 : ${titre} supprimée puis rendue garde ce qu’un autre y a écrit, ${allure}`, async ({ page }) => {
        const autre = { ...feuille(), id: 'v', nom: 'Autre', position: 1, lignes: [], colonnes: [], cellules: [] };
        expect((await lierA(page, [feuille(), autre])).type).toBe('sheet:bound');
        const presser = async (touches: string) => {
          await page.keyboard.press(touches);
          if (pause) await page.waitForTimeout(pause);
        };
        await saisir(page, frame, [1, 0], 'ici');
        await saisir(page, frame, [2, 0], 'ici aussi');
        await partis(page);
        expect(await appliquer(page, [ecrire('l2', 'c1', { v: 'ailleurs' })], 'ailleurs')).toBe('sheet:applied');
        await choisir(page, frame, 1, 0);
        for (const geste of gestes) {
          await editer(frame, geste);
          await page.waitForTimeout(attente);
        }
        for (let i = 0; i < 2 + gestes.length; i += 1) await presser('ControlOrMeta+z');
        await page.waitForTimeout(700);
        expect(await lire(frame, 'A1:A3', 'Un')).toEqual([['un'], ['ailleurs'], ['trois']]);
        for (let i = 0; i < 2; i += 1) await presser('ControlOrMeta+Shift+z');
        await page.waitForTimeout(700);
        expect(await lire(frame, 'A1:A3', 'Un')).toEqual([['un'], ['ailleurs'], ['ici aussi']]);
        // Refaite, la suppression se défait encore, et la case reste à l'autre.
        for (let i = 0; i < gestes.length; i += 1) await presser('ControlOrMeta+Shift+z');
        for (let i = 0; i < 2 + gestes.length; i += 1) await presser('ControlOrMeta+z');
        await page.waitForTimeout(700);
        expect(await lire(frame, 'A1:A3', 'Un')).toEqual([['un'], ['ailleurs'], ['trois']]);
      });

  /** Six nombres vers le bas depuis A1, quatre vers la droite. */
  const nombres = () => ({
    ...feuille(),
    cellules: [10, 20, 30, 40, 50, 60].flatMap((v, rang) => [
      { l: `l${rang + 1}`, c: 'c1', t: 'n', v: String(v) },
      ...(0 < rang && rang < 4 ? [{ l: 'l1', c: `c${rang + 1}`, t: 'n', v: String(v) }] : []),
    ]),
  });
  /** Formules écrites par un autre, qui montre encore toutes les lignes et toutes les colonnes de la feuille. */
  const formules = (dans: string, cases: [l: string, c: string, f: string][]) => {
    const { id, lignes, colonnes } = nombres();
    return {
      op: 'cellules.ecrire',
      feuille: dans,
      ordres: [{ feuille: id, lignes: lignes.map((ligne) => ligne.id), colonnes: colonnes.map(({ id: c }) => c) }],
      cellules: cases.map(([l, c, f]) => ({ l, c, t: 'n', v: '0', f })),
    };
  };

  for (const [titre, [ligne, colonne], retrait, plage, rendue, lues, montrees] of [
    ['la ligne 3', [2, 0], 'sansLigne', 'C6:C8', 'C7:C9', ['A4+1', 'SUM(A2:A5)', 'A6'], ['A3+1', 'SUM(A2:A4)', 'A5']],
    ['la ligne 1', [0, 0], 'sansLigne', 'C6:C8', 'C7:C9', ['A4+1', 'SUM(A3:A5)', 'A6'], ['A3+1', 'SUM(A2:A4)', 'A5']],
    [
      'la colonne B',
      [0, 1],
      'sansColonne',
      'B7:B9',
      'C7:C9',
      ['C1+1', 'SUM(A1:D1)', 'D1'],
      ['B1+1', 'SUM(A1:C1)', 'C1'],
    ],
  ] as const)
    test(`ANN-38 : ${titre} supprimée ici, une formule écrite ailleurs avant de l’apprendre lit les mêmes cases`, async ({
      page,
    }) => {
      expect((await lierA(page, [nombres(), feuilleNeuve('Autre', 'v', 1)])).type).toBe('sheet:bound');
      await choisir(page, frame, ligne, colonne);
      await editer(frame, retrait);
      await partis(page);
      const ecrites = formules(
        'u',
        lues.map((f, rang) => [`l${rang + 7}`, 'c3', `=${f}`]),
      );
      const lointaines = formules(
        'v',
        lues.map((f, rang) => [`vl${rang + 1}`, 'vc1', `=${f.replace(/([A-D]\d(:[A-D]\d)?)/, 'Un!$1')}`]),
      );
      expect(await appliquer(page, [ecrites, lointaines], 'ailleurs')).toBe('sheet:applied');
      const enListe = async (cases: string, nom: string) => (await lire(frame, cases, nom, true)).flat();
      const loin = (textes: readonly string[]) => textes.map((f) => f.replace(/([A-D]\d(:[A-D]\d)?)/, 'Un!$1'));
      expect(await enListe(plage, 'Un')).toEqual(montrees);
      expect(await enListe('A1:A3', 'Autre')).toEqual(loin(montrees));
      // Défaite, la suppression rend la ligne ou la colonne : ces formules lisent toujours les mêmes cases.
      await defaire(page);
      expect(await lire(frame, 'A1:A6', 'Un')).toEqual([['10'], ['20'], ['30'], ['40'], ['50'], ['60']]);
      expect(await enListe(rendue, 'Un')).toEqual(lues);
      expect(await enListe('A1:A3', 'Autre')).toEqual(loin(lues));
    });

  /** Lignes que montre l'écran, par leur première case ; vide pour une ligne ajoutée ailleurs. */
  const premieres = async () => (await lire(frame, 'A1:A7', 'Un')).flat();
  const ajoutee = (position: number, apres: string[]) => ({
    op: 'lignes.inserer',
    feuille: 'u',
    position,
    ids: ['neuve'],
    apres,
  });

  for (const [titre, retiree, position, voisines, avant, apres] of [
    ['sous la ligne 4', 2, 3, ['l1', 'l2', 'l4'], '10 20 40  50 60 ', '10 20 30 40  50 60'],
    ['au-dessus de la ligne 3', 2, 2, ['l1', 'l2'], '10 20  40 50 60 ', '10 20  30 40 50 60'],
    ['sous la ligne 3', 2, 2, ['l1', 'l2', 'l3'], '10 20  40 50 60 ', '10 20 30  40 50 60'],
    ['en tête', 0, 0, [], ' 20 30 40 50 60 ', ' 10 20 30 40 50 60'],
    ['au-dessus de la dernière, supprimée ici', 5, 5, ['l3', 'l4', 'l5'], '10 20 30 40 50  ', '10 20 30 40 50  60'],
  ] as const)
    test(`ANN-39 : une ligne ajoutée ailleurs ${titre} garde sa place, et la ligne supprimée ici revient`, async ({
      page,
    }) => {
      const sixLignes = { ...nombres(), lignes: nombres().lignes.slice(0, 6) };
      expect((await lierA(page, [sixLignes])).type).toBe('sheet:bound');
      await saisir(page, frame, [0, 2], '=SUM(A2:A6)');
      await choisir(page, frame, retiree, 0);
      await editer(frame, 'sansLigne');
      await partis(page);
      expect(await appliquer(page, [ajoutee(position, [...voisines])], 'ailleurs')).toBe('sheet:applied');
      expect((await premieres()).join(' ')).toBe(avant);
      expect(await annulables(frame)).toEqual([true, false]);
      await defaire(page);
      expect((await premieres()).join(' ')).toBe(apres);
    });
});
