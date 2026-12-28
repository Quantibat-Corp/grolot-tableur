import type { Frame, Page } from '@playwright/test';
import {
  appliquer,
  envoyees,
  feuilleNeuve,
  FICHIER_VIDE,
  lierA,
  lire,
  ouvrir,
  viderRecus,
  type Feuille,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/** Formules sur plusieurs cases : une seule étendue à l'écran, celle que Grolot enregistre, quoi qu'il arrive à côté. */

const nombre = (v: number) => ({ t: 'n', v: String(v) });
const formule = (f: string, v: string | number, mat?: string) => ({
  t: v === '#REF!' ? 'e' : 'n',
  v: String(v),
  f,
  ...(mat ? { s: { mat } } : {}),
});
/** Écriture reçue dans la feuille `id` : contenus par place « ligne:colonne ». */
const ecrire = (id: string, cases: Record<string, Record<string, unknown>>) => ({
  op: 'cellules.ecrire',
  feuille: id,
  cellules: feuilleNeuve('', id, 0, cases).cellules,
});
const ligne = (id: string, position: number, neuve: string, decaler?: true) => ({
  op: 'lignes.inserer',
  feuille: id,
  position,
  ids: [neuve],
  ...(decaler ? { decaler } : {}),
});

const SUITE = '=SEQUENCE(Deux!B1,Deux!B2)';
const deux = (lignes: number, colonnes: number) =>
  feuilleNeuve('Deux', 'd', 1, { '1:2': nombre(lignes), '2:2': nombre(colonnes) });

/** Étendues de la feuille « Un », par adresse ; « * » : suit la taille de son résultat. */
const etendues = (frame: Frame): Promise<string[]> =>
  frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wbModel.getWorksheetByName('Un');
    const vues: string[] = [];
    for (let l = 0; l < 9; l += 1)
      for (let c = 0; c < 4; c += 1)
        ws._getCellNoEmpty(l, c, (cell: any) => {
          const parse = cell?.getFormulaParsed?.();
          const ref = parse?.getArrayFormulaRef?.();
          if (ref && ref.r1 === l && ref.c1 === c) vues.push(ref.getName() + (parse.getCm?.() ? '*' : ''));
        });
    return vues;
  });

/** Ce que l'écran renvoie dans la feuille « Un » : « place : contenu ». */
async function renvoyees(page: Page): Promise<string[]> {
  await page.waitForTimeout(700);
  const operations = await envoyees(page);
  await viderRecus(page);
  return operations
    .filter(({ feuille }) => feuille === 'u')
    .flatMap(({ cellules = [] }) =>
      cellules.map(({ l, c, v, f, m, s }: any) => [`${l}${c}`, f ?? '', v, m ?? s?.mat ?? ''].join(' ').trim()),
    );
}

type Scene = {
  titre: string;
  un?: Feuille;
  deux: Feuille;
  lots: unknown[][];
  plage: string;
  valeurs: string[][];
  etendues: string[];
  renvoyees?: string[];
};

const PRODUIT = '=SUM(Deux!B1:B2*Deux!B1:B2)';
const COPIE = '=Deux!B1:B2';
const PERDUE = '=SEQUENCE(#REF!,Deux!B1)';
const TRIPLE = '=A1:A3*2';
/** Une formule fixe sur trois cases, `C1:C3`, qui double les trois nombres de la première colonne. */
const fixe = () =>
  feuilleNeuve('Un', 'u', 0, {
    '1:1': nombre(10),
    '2:1': nombre(20),
    '3:1': nombre(30),
    '1:3': formule(TRIPLE, 20, '3x1'),
    '2:3': formule(TRIPLE, 40),
    '3:3': formule(TRIPLE, 60),
  });
const SCENES: Scene[] = [
  {
    titre: 'une ligne ajoutée ici pendant que la formule arrivait, étendue corrigée ensuite',
    deux: deux(3, 2),
    lots: [
      [ligne('u', 1, 'ici', true)],
      [
        ecrire('u', {
          '1:3': formule(SUITE, 1, '3x2d'),
          '1:4': formule(SUITE, 2),
          '2:3': formule(SUITE, 3),
          '2:4': formule(SUITE, 4),
          '3:3': formule(SUITE, 5),
          '3:4': formule(SUITE, 6),
        }),
      ],
      [
        ecrire('u', {
          '1:4': formule(SUITE, 2),
          '2:3': formule(SUITE, 3),
          '2:4': formule(SUITE, 4),
          '3:3': formule(SUITE, 5),
          '3:4': formule(SUITE, 6),
          '1:3': formule(SUITE, 1, '4x2d'),
        }),
      ],
    ],
    plage: 'C1:D5',
    valeurs: [
      ['1', '2'],
      ['3', '4'],
      ['5', '6'],
      ['', ''],
      ['', ''],
    ],
    etendues: ['C1:D3*'],
  },
  {
    titre: 'formule reçue, décalée par une ligne et rétrécie, en un seul lot',
    deux: deux(1, 2),
    lots: [
      [
        ecrire('u', { '4:2': formule(SUITE, 1, '1x2d'), '4:3': formule(SUITE, 2) }),
        ligne('d', 0, 'dn'),
        ecrire('u', {
          '4:2': formule('=SEQUENCE(Deux!B2,Deux!B3)', 1),
          '4:3': formule('=SEQUENCE(Deux!B2,Deux!B3)', 2),
        }),
        ecrire('d', { '2:2': nombre(1) }),
      ],
    ],
    plage: 'B4:C4',
    valeurs: [['1', '']],
    etendues: ['B4*'],
  },
  {
    titre: 'formule reçue, récrite par un nom de feuille et rétrécie, en un seul lot',
    deux: deux(1, 2),
    lots: [
      [
        ecrire('u', { '4:2': formule(SUITE, 1, '1x2d'), '4:3': formule(SUITE, 2) }),
        { op: 'feuille.modifier', feuille: 'd', nom: 'Trois' },
        ecrire('u', {
          '4:2': formule('=SEQUENCE(Trois!B1,Trois!B2)', 1),
          '4:3': formule('=SEQUENCE(Trois!B1,Trois!B2)', 2),
        }),
        ecrire('d', { '2:2': nombre(1) }),
      ],
    ],
    plage: 'B4:C4',
    valeurs: [['1', '']],
    etendues: ['B4*'],
  },
  {
    titre: 'une case du résultat mise en gras ailleurs, la source réduite',
    deux: deux(1, 2),
    lots: [
      [ecrire('u', { '4:2': formule(SUITE, 1, '1x2d'), '4:3': formule(SUITE, 2) })],
      [ecrire('u', { '4:3': { ...formule(SUITE, 2), s: { b: true } } }), ecrire('d', { '2:2': nombre(1) })],
    ],
    plage: 'B4:C4',
    valeurs: [['1', '']],
    etendues: ['B4*'],
  },
  {
    titre: 'formule fixe rendue simple ailleurs',
    deux: deux(1, 2),
    lots: [
      [ecrire('u', { '4:2': formule('=SUM(Deux!B1:B2)', 3, '2x1'), '5:2': formule('=SUM(Deux!B1:B2)', 3) })],
      [ecrire('u', { '4:2': { ...formule('=SUM(Deux!B1:B2)', 3), s: {} }, '5:2': { v: '' } })],
    ],
    plage: 'B4:B5',
    valeurs: [['3'], ['']],
    etendues: [],
    renvoyees: [],
  },
  {
    titre: 'formule fixe d’une seule case rendue simple ailleurs',
    deux: deux(1, 2),
    lots: [
      [ecrire('u', { '4:2': formule(PRODUIT, 5, '1x1') })],
      [ecrire('u', { '4:2': { ...formule(PRODUIT, 5), s: {} } })],
    ],
    plage: 'B4:B5',
    valeurs: [['5'], ['']],
    etendues: [],
    renvoyees: [],
  },
  {
    titre: 'formule fixe mise en gras ailleurs, étendue gardée',
    deux: deux(1, 2),
    lots: [
      [ecrire('u', { '4:2': formule(COPIE, 1, '2x1'), '5:2': formule(COPIE, 2) })],
      [
        ecrire('u', {
          '4:2': { ...formule(COPIE, 1), s: { mat: '2x1', b: true } },
          '5:2': { ...formule(COPIE, 2), s: { b: true } },
        }),
      ],
    ],
    plage: 'B4:B5',
    valeurs: [['1'], ['2']],
    etendues: ['B4:B5'],
    renvoyees: [],
  },
  {
    titre: 'formule fixe dont une case est vidée, puis redite avec la même étendue',
    un: fixe(),
    deux: deux(1, 2),
    lots: [[ecrire('u', { '3:3': { v: '' } }), ecrire('u', { '1:3': formule(TRIPLE, 20, '3x1') })]],
    plage: 'C1:C4',
    valeurs: [['20'], ['40'], ['60'], ['']],
    etendues: ['C1:C3'],
  },
  {
    titre: 'formule fixe gênée par un texte, puis dégagée, en un seul lot',
    un: fixe(),
    deux: deux(1, 2),
    lots: [
      [
        ecrire('u', { '1:3': formule(TRIPLE, 20, '1x1'), '2:3': { v: '' }, '3:3': { v: 'X' } }),
        ecrire('u', { '3:3': { v: '' } }),
        ecrire('u', { '1:3': formule(TRIPLE, 20, '3x1'), '2:3': formule(TRIPLE, 40), '3:3': formule(TRIPLE, 60) }),
      ],
    ],
    plage: 'C1:C4',
    valeurs: [['20'], ['40'], ['60'], ['']],
    etendues: ['C1:C3'],
    renvoyees: [],
  },
  {
    titre: 'ligne supprimée puis rendue au milieu d’une formule fixe, en un seul lot',
    un: fixe(),
    deux: deux(1, 2),
    lots: [
      [
        { op: 'lignes.supprimer', feuille: 'u', ids: ['ul2'] },
        ecrire('u', { '1:3': formule('=A1:A2*2', 20, '2x1'), '3:3': formule('=A1:A2*2', 60) }),
        ligne('u', 1, 'rendue'),
        {
          op: 'cellules.ecrire',
          feuille: 'u',
          cellules: [
            { l: 'rendue', c: 'uc1', ...nombre(20) },
            { l: 'ul1', c: 'uc3', ...formule(TRIPLE, 20, '2x1') },
            { l: 'rendue', c: 'uc3', ...formule(TRIPLE, 40) },
            { l: 'ul3', c: 'uc3', t: 's', v: '' },
          ],
        },
        ecrire('u', { '1:3': formule(TRIPLE, 20, '3x1') }),
      ],
    ],
    plage: 'C1:C4',
    valeurs: [['20'], ['40'], ['60'], ['']],
    etendues: ['C1:C3'],
  },
  {
    titre: 'référence perdue dans un classeur créé dans Grolot',
    un: feuilleNeuve('Un', 'u', 0, { '1:1': formule(PERDUE, 1, '2x1d'), '2:1': formule(PERDUE, 2) }),
    deux: deux(1, 2),
    lots: [],
    plage: 'A1:A2',
    valeurs: [['#REF!'], ['']],
    etendues: ['A1*'],
    renvoyees: [`ul1uc1 ${PERDUE.replace('=', '=_xlfn.')} #REF! 1x1d`, 'ul2uc1'],
  },
];

test.describe('Grolot : formules sur plusieurs cases', () => {
  test.describe.configure({ timeout: 120_000 });
  let frame: Frame;

  test.beforeEach(async ({ page }) => {
    frame = await ouvrir(page, FICHIER_VIDE);
  });

  for (const scene of SCENES)
    test(`ETE-01 : ${scene.titre}`, async ({ page }) => {
      const un = scene.un ?? feuilleNeuve('Un', 'u', 0);
      expect((await lierA(page, [un, scene.deux])).type).toBe('sheet:bound');
      if (scene.lots.length) await renvoyees(page);
      for (const lot of scene.lots) expect(await appliquer(page, lot)).toBe('sheet:applied');
      const parties = await renvoyees(page);
      expect(await lire(frame, scene.plage, 'Un')).toEqual(scene.valeurs);
      expect(await etendues(frame)).toEqual(scene.etendues);
      if (scene.renvoyees) expect(parties).toEqual(scene.renvoyees);
      // Un second passage ne trouve plus rien à dire.
      expect(await renvoyees(page)).toEqual([]);
    });

  test('ETE-02 : une formule fixe effacée puis rendue par Ctrl+Z reste fixe, et suit la ligne ajoutée ensuite', async ({
    page,
  }) => {
    const F = '=A1:A3';
    const un = feuilleNeuve('Un', 'u', 0, {
      '1:1': nombre(10),
      '2:1': nombre(20),
      '3:1': nombre(30),
      '1:3': formule(F, 10, '3x1'),
      '2:3': formule(F, 20),
      '3:3': formule(F, 30),
    });
    await lierA(page, [un]);
    await renvoyees(page);
    const agir = (geste: 'effacer' | 'asc_Undo' | 'asc_Redo') =>
      frame.evaluate((nom) => {
        const { Asc, AscCommon } = window as any;
        if (nom !== 'effacer') return Asc.editor[nom]();
        AscCommon.History.Create_NewPoint();
        Asc.editor.wbModel.getActiveWs().getRange3(0, 2, 2, 2).cleanText();
      }, geste);
    await agir('effacer');
    expect(await renvoyees(page)).toEqual(['ul1uc3', 'ul2uc3', 'ul3uc3']);
    for (const geste of ['asc_Undo', 'asc_Redo', 'asc_Undo'] as const) {
      await agir(geste);
      const rendue = geste === 'asc_Undo';
      expect(await etendues(frame)).toEqual(rendue ? ['C1:C3'] : []);
      expect((await renvoyees(page))[0]).toBe(rendue ? `ul1uc3 ${F} 10 3x1` : 'ul1uc3');
    }
    expect(await appliquer(page, [ligne('u', 2, 'note', true)])).toBe('sheet:applied');
    expect(await etendues(frame)).toEqual(['C1:C4']);
  });
});
