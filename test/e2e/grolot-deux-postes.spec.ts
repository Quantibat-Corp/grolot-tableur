import { Classeur, Poste, type Geste, type Operation, type Photo } from './lib/grolot-postes';
import { expect, test } from './lib/l0';
import { prng } from './lib/prng';

/**
 * Deux personnes sur le même classeur : après chaque geste, la base et les deux écrans montrent les mêmes cases. Les scènes
 * rejouent un ordre précis de gestes ; les parties, des suites tirées au sort.
 */

/** Écriture d'une autre source que les deux postes. */
type Recue = { recue: Operation[] };
/** Valeurs attendues sur les deux écrans, par case de la feuille « A » (ou « B!E1 »). */
type Vues = Record<string, string>;
type Pas = [poste: 1 | 2, geste: Geste, ...details: string[]] | Recue | Vues;

const cellule = (place: string, contenu: Record<string, unknown>, feuille = 'a') => ({
  l: `${feuille}l${place.slice(1)}`,
  c: `${feuille}c${place.charCodeAt(0) - 64}`,
  t: 'n',
  ...contenu,
});
const ecrire = (cases: Record<string, Record<string, unknown>>, feuille = 'a') => ({
  op: 'cellules.ecrire',
  feuille,
  cellules: Object.entries(cases).map(([place, contenu]) => cellule(place, contenu, feuille)),
});
const SUITE = '=SEQUENCE(3)';
/** Étendue sur une ligne, dont la taille se lit dans la feuille « B ». */
const large = (feuille: string, mat?: string) => {
  const f = `=_xlfn.SEQUENCE(${feuille}!A1,${feuille}!A2)`;
  return { B8: { v: '1', f, ...(mat ? { s: { mat } } : {}) }, C8: { v: '2', f } };
};

const SCENES: Record<string, Record<string, Pas[]>> = {
  'ANN-26 : formule reçue, geste d’ici défait puis refait': {
    'une ligne ajoutée au-dessus de ce qu’elle lit': [
      [1, 'ajoute une ligne', 'A1'],
      [2, 'tape', 'D2', '=A2*5'],
      { D2: '50' },
      [1, 'annule'],
      { D1: '50', D2: '40' },
      [1, 'rétablit'],
      { D1: '', D2: '50', D3: '40' },
    ],
    'une ligne ajoutée au milieu de ce qu’elle lit': [
      [1, 'ajoute une ligne', 'A3'],
      [2, 'tape', 'E9', '=SUM(D1:D7)'],
      { E9: '410' },
      [1, 'annule'],
      { E8: '410', E9: '' },
    ],
    'la ligne ajoutée est justement celle qu’elle lit : elle reste': [
      [1, 'ajoute une ligne', 'A1'],
      [2, 'tape', 'D3', '=A1+7'],
      [1, 'annule'],
      { A1: '', A2: '10', D3: '7' },
    ],
    'une ligne supprimée': [
      [1, 'retire la ligne', 'A1'],
      [2, 'tape', 'D2', '=A2*5'],
      [1, 'annule'],
      { A1: '10', D3: '150' },
    ],
    'une colonne ajoutée': [[1, 'ajoute une colonne', 'A1'], [2, 'tape', 'E2', '=B2*5'], [1, 'annule'], { D2: '100' }],
    'une ligne ajoutée dans la feuille qu’elle lit depuis une autre': [
      [1, 'ajoute une ligne', 'A1'],
      [2, 'ouvre', '1'],
      [2, 'tape', 'E1', '=A!A3*5'],
      [1, 'annule'],
      { 'B!E1': '100' },
    ],
    'la feuille qu’elle lit, renommée': [
      [1, 'ouvre', '1'],
      [1, 'renomme', 'Neuf'],
      [1, 'ouvre', '0'],
      [2, 'tape', 'E1', '=Neuf!A2*5'],
      [1, 'annule'],
      { E1: '100', 'B!A2': '20' },
    ],
    'la case qu’elle lit, coupée puis collée là': [
      [1, 'coupe', 'A2'],
      [1, 'colle', 'C8'],
      [2, 'tape', 'E3', '=C8*5'],
      [1, 'annule'],
      { E3: '100' },
    ],
    'les cases qu’elle lit, poussées vers le bas': [
      [1, 'pousse vers le bas', 'A3'],
      [2, 'tape', 'E1', '=A5*5'],
      [1, 'annule'],
      { A4: '40', E1: '200' },
    ],
  },
  'ANN-27 : gestes d’avant une écriture qui déplace autre chose': {
    'une feuille renommée ailleurs': [
      [1, 'ajoute une ligne', 'A1'],
      [1, 'tape', 'E3', 'ICI'],
      [2, 'ouvre', '1'],
      [2, 'renomme', 'Bis'],
      [1, 'annule'],
      { E3: '', A2: '10' },
      [1, 'annule'],
      { A1: '10' },
    ],
    'une colonne ajoutée dans une autre feuille': [
      [1, 'ajoute une ligne', 'A1'],
      [1, 'tape', 'E3', 'ICI'],
      [2, 'ouvre', '1'],
      [2, 'ajoute une colonne', 'A1'],
      [1, 'annule'],
      [1, 'annule'],
      { A1: '10', E3: '' },
    ],
    'une colonne élargie ailleurs': [
      [1, 'tape', 'C1', 'UN'],
      [1, 'ajoute une ligne', 'A8'],
      [1, 'tape', 'C3', 'TROIS'],
      { recue: [{ op: 'colonne.modifier', colonne: 'ac5', largeur: 30 }] },
      [1, 'annule'],
      [1, 'annule'],
      [1, 'annule'],
      { C1: '', C3: '' },
    ],
    'un texte qui déborde écrit ailleurs': [
      [1, 'tape', 'C1', 'Peinture acrylique mate sur plafonds'],
      [1, 'tape', 'E1', 'PREMIER'],
      [2, 'tape', 'A8', 'Plafonds suspendus du couloir'],
      [1, 'annule'],
      // L'éditeur élargit seul la colonne d'un long texte : un geste à part.
      [1, 'annule'],
      [1, 'annule'],
      { C1: '', E1: '', A8: 'Plafonds suspendus du couloir' },
    ],
    'une colonne retirée, lue par une feuille supprimée ici': [
      [1, 'tape', 'E7', '=B!A2+1'],
      [1, 'retire la feuille'],
      [2, 'retire la colonne', 'B1'],
      { 'B!A2': '20', 'B!B2': '' },
    ],
  },
  'ANN-28 : note changée ailleurs': {
    'elle reste, Ctrl+Z puis « Rétablir »': [
      [1, 'note', 'B2', 'ICI'],
      { recue: [ecrire({ B2: { t: 's', v: 'A2', n: 'AILLEURS' } })] },
      [1, 'annule'],
      { B2: 'A2 note AILLEURS' },
      [1, 'rétablit'],
      { B2: 'A2 note AILLEURS' },
      [1, 'annule'],
      { B2: 'A2 note AILLEURS' },
    ],
  },
  'ETE-03 : formule étendue et gestes de l’autre poste': {
    'tapée sur une case déjà remplie ici': [
      [1, 'tape', 'E2', 'ICI'],
      [2, 'tape', 'E2', SUITE],
      [1, 'annule'],
      { E2: '1', E3: '2', E4: '3' },
      [1, 'rétablit'],
      { E2: '1', E3: '2', E4: '3' },
    ],
    'couvre une case remplie ici puis vidée': [
      [1, 'tape', 'E3', 'ICI'],
      [2, 'efface', 'E3'],
      [2, 'tape', 'E2', SUITE],
      [1, 'annule'],
      [1, 'rétablit'],
      { E2: '1', E3: '2', E4: '3' },
    ],
    'gênée par un texte tapé ailleurs, défaite puis refaite': [
      [1, 'tape', 'E2', SUITE],
      [2, 'tape', 'E3', 'AILLEURS'],
      { E2: '#SPILL!', E3: 'AILLEURS', E4: '' },
      [1, 'annule'],
      { E2: '', E3: 'AILLEURS' },
      [1, 'rétablit'],
      { E2: '#SPILL!', E3: 'AILLEURS', E4: '' },
    ],
    'gênée puis libérée par l’autre': [
      [1, 'tape', 'E6', SUITE],
      [2, 'tape', 'E7', '=A1*2'],
      { E6: '#SPILL!', E7: '20', E8: '' },
      [2, 'annule'],
      { E6: '1', E7: '2', E8: '3' },
      [2, 'tape', 'E7', 'AILLEURS'],
      [2, 'efface', 'E7'],
      { E6: '1', E7: '2', E8: '3' },
    ],
    'agrandie ailleurs par ce qu’elle lit': [
      [1, 'tape', 'C1', '2'],
      [1, 'tape', 'E2', '=SEQUENCE(C1)'],
      [2, 'tape', 'C1', '4'],
      { E2: '1', E3: '2', E4: '3', E5: '4' },
      [1, 'annule'],
      { E2: '', E3: '', E4: '', E5: '' },
      [1, 'rétablit'],
      { E2: '1', E5: '4' },
      [1, 'annule'],
      [1, 'annule'],
      { C1: '4', E2: '' },
    ],
    'reçue en largeur, récrite par un renommage, puis réduite dans le même envoi': [
      {
        recue: [
          ecrire({ A1: { v: '1' }, A2: { v: '2' } }, 'b'),
          ecrire(large('B', '1x2d')),
          { op: 'feuille.modifier', feuille: 'b', nom: 'Trois' },
          ecrire(large('Trois')),
        ],
      },
      { B8: '1', C8: '2', D8: '' },
      { recue: [ecrire({ A2: { v: '1' } }, 'b')] },
      { B8: '1', C8: '' },
    ],
    'recopiée vers le bas quand une autre la gêne': [
      [1, 'tape', 'E8', SUITE],
      [1, 'tape', 'E6', SUITE],
      { E6: '#SPILL!', E8: '1' },
      [1, 'recopie', 'E8:E10'],
      [2, 'gras', 'A1'],
    ],
    'recopiée sur ses propres cases, puis défaite': [
      [1, 'tape', 'E6', SUITE],
      [1, 'recopie', 'E6:E8'],
      { E6: '#SPILL!', E7: '1', E8: '1' },
      [1, 'annule'],
      { E6: '1', E7: '2', E8: '3' },
      [2, 'gras', 'A1'],
      [1, 'rétablit'],
      { E6: '#SPILL!', E7: '1', E8: '1' },
    ],
    'gênée par la même, que l’autre efface': [
      [1, 'tape', 'E7', SUITE],
      [1, 'tape', 'E6', SUITE],
      [2, 'efface', 'E7'],
      { E6: '1', E7: '2', E8: '3', E9: '' },
      [2, 'annule'],
      { E6: '#SPILL!', E7: '1', E8: '2', E9: '3' },
    ],
  },
  'ETE-04 : couper et coller autour d’une formule étendue': {
    'un texte collé sous elle': [
      [1, 'tape', 'E1', SUITE],
      [1, 'coupe', 'B4'],
      [1, 'colle', 'E2'],
      { E1: '#SPILL!', E2: 'A4', E3: '', B4: '' },
      [1, 'annule'],
      { E1: '1', E2: '2', E3: '3', B4: 'A4' },
      [1, 'rétablit'],
      { E1: '#SPILL!', E2: 'A4' },
      [1, 'efface', 'E2'],
      { E1: '1', E2: '2', E3: '3' },
    ],
    'un texte collé sous celle de l’autre, qu’une somme lit': [
      [1, 'tape', 'E1', SUITE],
      [1, 'tape', 'D8', '=SUM(E2:E3)'],
      { D8: '5' },
      [2, 'coupe', 'A4'],
      [2, 'colle', 'E2'],
      { E1: '#SPILL!', E2: '40', D8: '40' },
      [2, 'annule'],
      { E1: '1', E2: '2', D8: '5' },
      [2, 'rétablit'],
      [1, 'annule'],
      [1, 'annule'],
      { E1: '', E2: '40' },
    ],
    'des cases vides collées sur elle': [
      [1, 'tape', 'E7', SUITE],
      [1, 'coupe', 'C8:C9'],
      [1, 'colle', 'E8'],
      { E7: '1', E8: '2', E9: '3' },
      [1, 'annule'],
      { E7: '1', E8: '2', E9: '3' },
      [1, 'rétablit'],
      { E7: '1', E8: '2', E9: '3' },
    ],
    'toute son étendue': [
      [1, 'tape', 'E1', SUITE],
      [1, 'coupe', 'E1:E3'],
      [1, 'colle', 'C1'],
      { C1: '1', C2: '2', C3: '3', E1: '', E2: '' },
      [1, 'annule'],
      { C1: '', C2: '', E1: '1', E2: '2', E3: '3' },
      [1, 'rétablit'],
      { C1: '1', C3: '3', E3: '' },
    ],
    'sa première case seule': [
      [1, 'tape', 'E7', SUITE],
      [1, 'coupe', 'E7'],
      [1, 'colle', 'C7'],
      { C7: '1', C8: '2', C9: '3', E7: '', E8: '', E9: '' },
      [1, 'annule'],
      { C7: '', C8: '', E7: '1', E8: '2', E9: '3' },
      [1, 'rétablit'],
      { C7: '1', C9: '3', E9: '' },
    ],
    'sa première case, sur sa propre suite': [
      [1, 'tape', 'E7', SUITE],
      [1, 'coupe', 'E7'],
      [1, 'colle', 'E8'],
      { E7: '', E8: '1', E9: '2', E10: '3' },
      [1, 'annule'],
      { E7: '1', E8: '2', E9: '3', E10: '' },
    ],
    'une case du milieu, qui part avec sa valeur': [
      [1, 'tape', 'E7', SUITE],
      [1, 'coupe', 'E8'],
      [1, 'colle', 'C2'],
      { C1: '', C2: '2', C3: '', E7: '1', E8: '2', E9: '3' },
      [1, 'annule'],
      { C2: '', E7: '1', E8: '2', E9: '3' },
      [1, 'rétablit'],
      { C2: '2', E7: '1', E8: '2', E9: '3' },
    ],
    'une case du milieu de celle de l’autre, vers une autre feuille': [
      [2, 'tape', 'E7', SUITE],
      [1, 'coupe', 'E8:E9'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'E1'],
      { 'B!E1': '2', 'B!E2': '3', 'B!E3': '', E7: '1', E8: '2', E9: '3' },
      [1, 'annule'],
      { 'B!E1': '', 'B!E2': '', E8: '2', E9: '3' },
      [1, 'rétablit'],
      { 'B!E1': '2', 'B!E2': '3', E8: '2', E9: '3' },
    ],
    'une case du milieu, plus bas dans sa propre étendue': [
      [1, 'tape', 'E7', SUITE],
      [1, 'coupe', 'E8'],
      [1, 'colle', 'E9'],
      { E7: '#SPILL!', E8: '', E9: '2' },
      [1, 'annule'],
      { E7: '1', E8: '2', E9: '3' },
      [1, 'rétablit'],
      { E7: '#SPILL!', E8: '', E9: '2' },
    ],
    'une case du milieu copiée entre deux textes': [
      [1, 'tape', 'C1', 'HAUT'],
      [1, 'tape', 'C3', 'BAS'],
      [1, 'tape', 'E7', SUITE],
      [1, 'copie', 'E8'],
      [1, 'colle', 'C2'],
      { C1: 'HAUT', C2: '2', C3: 'BAS', E7: '1', E8: '2', E9: '3' },
      [1, 'annule'],
      { C1: 'HAUT', C2: '', C3: 'BAS' },
    ],
    'vers une autre feuille, effacée, puis tout défait': [
      [1, 'tape', 'E7', SUITE],
      [1, 'coupe', 'E7:E9'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'E1'],
      { E7: '', E8: '', 'B!E1': '1', 'B!E3': '3' },
      [1, 'efface', 'E1:E3'],
      { 'B!E1': '', 'B!E3': '' },
      [1, 'annule'],
      { 'B!E1': '1', 'B!E3': '3' },
      [1, 'annule'],
      { E7: '1', E9: '3', 'B!E1': '', 'B!E2': '', 'B!E3': '' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { E7: '', 'B!E1': '' },
    ],
  },
};

const valeur = (photos: Photo[], place: string) => {
  const [nom, adresse] = place.includes('!') ? place.split('!') : ['A', place];
  const cases = photos.find((feuille) => feuille.nom === nom)?.cases;
  return cases?.[adresse]?.replace(/^=.*→/, '') ?? '';
};

for (const [regle, scenes] of Object.entries(SCENES))
  test.describe(regle, () => {
    test.describe.configure({ timeout: 120_000 });
    for (const [titre, pas] of Object.entries(scenes))
      test(titre, async ({ browser, baseURL }, testInfo) => {
        const postes = [await Poste.ouvrir(browser, baseURL), await Poste.ouvrir(browser, baseURL)];
        const classeur = await Classeur.lier(postes);
        for (const [rang, un] of pas.entries()) {
          const repere = `pas ${rang + 1} : ${JSON.stringify(un)}`;
          if (Array.isArray(un)) {
            const [poste, geste, ...details] = un;
            expect(await classeur.jouer(poste - 1, geste, ...details), repere).toEqual([]);
          } else if (Array.isArray(un.recue)) expect(await classeur.recevoir(un.recue), repere).toEqual([]);
          else {
            const photos = await postes[0].photo();
            const vues = Object.fromEntries(Object.keys(un).map((place) => [place, valeur(photos, place)]));
            expect(vues, repere).toEqual(un);
          }
        }
        for (const poste of postes) await poste.fermer(testInfo);
      });
  });

/** Gestes d'une partie, plus fréquents quand leur poids est grand. */
const TIRAGE: [poids: number, geste: Geste][] = [
  [6, 'tape'],
  [2, 'efface'],
  [2, 'gras'],
  [2, 'ajoute une ligne'],
  [2, 'retire la ligne'],
  [1, 'ajoute une colonne'],
  [1, 'retire la colonne'],
  [2, 'copie'],
  [2, 'coupe'],
  [1, 'trie'],
  [1, 'recopie'],
  [1, 'ouvre'],
  [0.5, 'renomme'],
  [0.5, 'pousse vers le bas'],
  [0.5, 'remonte les cases'],
  [7, 'annule'],
  [4, 'rétablit'],
];
const TOTAL = TIRAGE.reduce((somme, [poids]) => somme + poids, 0);

/** Un geste tiré au sort ; copier et couper se finissent par un collage. */
function tirer(alea: () => number, marque: string): [Geste, ...string[]][] {
  const entre = (n: number) => Math.floor(alea() * n);
  const place = (hauteur = 1, colonne = entre(5)) => {
    const ligne = entre(8) + 1;
    const lettre = String.fromCharCode(65 + colonne);
    return `${lettre}${ligne}:${lettre}${ligne + hauteur - 1}`;
  };
  let reste = alea() * TOTAL;
  const [, geste] = TIRAGE.find(([poids]) => (reste -= poids) <= 0) ?? TIRAGE[0];
  if (geste === 'tape') {
    const formules = [`=A${entre(8) + 1}*3`, `=SUM(A1:A${3 + entre(5)})`, `=B!A${1 + entre(6)}+1`, SUITE];
    return entre(3) ? [[geste, place(), marque]] : [[geste, place(1, 3 + entre(2)), formules[entre(4)]]];
  }
  if (geste === 'copie' || geste === 'coupe')
    return [
      [geste, place(1 + entre(2))],
      ['colle', place()],
    ];
  if (geste === 'trie') return [[geste, 'A1:B6']];
  if (geste === 'ouvre') return [[geste, String(entre(2))]];
  if (geste === 'renomme') return [[geste, marque]];
  return [[geste, place(geste === 'recopie' ? 3 : 1 + entre(2))]];
}

/** Parties jouées d'office, par leur graine ; `GROLOT_PARTIES=100-400` en joue d'autres. */
const [de, a] = (process.env.GROLOT_PARTIES ?? '1-12').split('-').map(Number);
const GESTES_PAR_PARTIE = 14;

test.describe('PAR : parties tirées au sort', () => {
  for (const nombre of [2, 1])
    test(`${nombre === 2 ? 'PAR-01 : à deux postes' : 'PAR-02 : à un poste, tout se défait et se refait'}`, async ({
      browser,
      baseURL,
    }, testInfo) => {
      test.setTimeout(60_000 + (a - de + 1) * 40_000);
      const postes: Poste[] = [];
      for (let rang = 0; rang < nombre; rang += 1) postes.push(await Poste.ouvrir(browser, baseURL));
      for (let graine = de; graine <= a; graine += 1) {
        const alea = prng(graine);
        const classeur = await Classeur.lier(postes);
        const avant = await postes[0].photo();
        const joues: string[] = [];
        for (let rang = 0; rang < GESTES_PAR_PARTIE; rang += 1) {
          const poste = nombre === 2 && alea() > 0.6 ? 1 : 0;
          for (const geste of tirer(alea, `P${poste + 1}-${rang}`)) {
            joues.push(`${poste + 1} ${geste.join(' ')}`);
            expect(await classeur.jouer(poste, ...geste), `graine ${graine}\n${joues.join('\n')}`).toEqual([]);
          }
        }
        if (nombre === 2) continue;
        const jusquAuBout = async (geste: 'annule' | 'rétablit') => {
          while ((await postes[0].pile())[geste === 'annule' ? 0 : 1])
            expect(await classeur.jouer(0, geste), `graine ${graine}, ${geste}\n${joues.join('\n')}`).toEqual([]);
          return postes[0].photo();
        };
        const fin = await jusquAuBout('rétablit');
        expect(await jusquAuBout('annule'), `graine ${graine}, tout défait\n${joues.join('\n')}`).toEqual(avant);
        expect(await jusquAuBout('rétablit'), `graine ${graine}, tout refait\n${joues.join('\n')}`).toEqual(fin);
      }
      for (const poste of postes) await poste.fermer(testInfo);
    });
});
