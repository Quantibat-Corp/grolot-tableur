import { Classeur, Poste, type Geste, type Operation, type Pas as PasDunPoste, type Photo } from './lib/grolot-postes';
import { expect, test } from './lib/l0';
import { prng } from './lib/prng';

/**
 * Deux personnes sur le même classeur : après chaque geste, la base et les deux écrans montrent les mêmes cases. Les scènes
 * rejouent un ordre précis de gestes ; les parties, des suites tirées au sort. Rouvert ensuite, le classeur est le même.
 */

/** Écriture d'une autre source que les deux postes. */
type Recue = { recue: Operation[]; ensemble?: undefined; trait?: undefined };
/** Valeurs attendues sur les deux écrans, par case de la feuille « A » (ou « B!E1 »). */
type Vues = Record<string, string>;
/** Gestes du poste 2, reçus d'un coup par le poste 1. */
type Ensemble = { ensemble: PasDunPoste[]; recue?: undefined; trait?: undefined };
/** Gestes du poste 1 faits à la suite : ils partent ensemble. */
type Trait = { trait: PasDunPoste[]; recue?: undefined; ensemble?: undefined };
type Pas = [poste: 1 | 2, ...PasDunPoste] | Recue | Ensemble | Trait | Vues;

/** Formule qui remplit deux lignes de deux colonnes. */
const CARRE = '=SEQUENCE(2,2)';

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
/** Liste des statuts, telle que Grolot la repose quand ses lignes changent. */
const STATUTS = {
  op: 'feuille.modifier',
  feuille: 'a',
  validations: [{ l1: 'al1', c1: 'ac3', l2: 'al6', c2: 'ac3', valeurs: ['Non commencé', 'En cours'] }],
};
const SUITE = '=SEQUENCE(3)';
const PAIRE = '=_xlfn.SEQUENCE(1,2)';
const DOUBLES = '=A2:A5*2.5';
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
    'une ligne supprimée, rendue, lue ailleurs, puis supprimée de nouveau': [
      [1, 'retire la ligne', 'A2'],
      [1, 'annule'],
      [2, 'tape', 'E5', '=A2*5'],
      { A2: '20', E5: '100' },
      [1, 'rétablit'],
      { A2: '30', E4: '#REF!' },
      [1, 'annule'],
      { A2: '20' },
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
    'une ligne ajoutée dans une autre feuille, après un défilement': [
      [1, 'tape', 'P38', 'LOIN'],
      [1, 'retire la ligne', 'A3'],
      { A3: '40', P37: 'LOIN' },
      { recue: [{ op: 'lignes.inserer', feuille: 'b', position: 0, ids: ['neuve'] }] },
      [1, 'annule'],
      { A3: '30', P38: 'LOIN' },
      [1, 'annule'],
      { P38: '' },
    ],
    'une liste de choix reposée sur la feuille, puis tout défait et refait': [
      [1, 'ajoute une ligne', 'A4'],
      [1, 'tape', 'B4', 'Neuf'],
      { recue: [STATUTS] },
      [1, 'annule'],
      [1, 'annule'],
      { A4: '40', B4: 'A4' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { A4: '', B4: 'Neuf', A5: '40' },
    ],
    'un tri, une ligne ajoutée dans une autre feuille': [
      [1, 'trie', 'B1:B6'],
      [1, 'tape', 'E3', 'ICI'],
      [2, 'ouvre', '1'],
      [2, 'ajoute une ligne', 'A1'],
      [1, 'annule'],
      { E3: '', 'B!A3': '20' },
      [1, 'annule'],
      { B1: 'A1', B6: 'A6' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { E3: 'ICI' },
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
  'ANN-35 : une formule tapée ici, puis les cases qu’elle lit coupées ailleurs': {
    'la formule se défait et se refait': [
      [1, 'tape', 'E5', '=A5*3'],
      [2, 'coupe', 'A5'],
      [2, 'colle', 'C8'],
      { A5: '', C8: '50', E5: '150' },
      [1, 'annule'],
      { E5: '', C8: '50' },
      [1, 'rétablit'],
      { E5: '150' },
    ],
    'retapée ici, elle reprend sa première forme sur la nouvelle place': [
      [1, 'tape', 'E5', '=$A$5*3'],
      [1, 'tape', 'E5', '=A5*4+A1'],
      [2, 'coupe', 'A5'],
      [2, 'colle', 'C8'],
      { E5: '210' },
      [1, 'annule'],
      { E5: '150' },
      [1, 'annule'],
      { E5: '' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { E5: '210' },
    ],
    'une plage entière, vers une autre feuille': [
      [1, 'tape', 'E1', '=SUM(A1:A3)'],
      [1, 'tape', 'E2', '=A2+1'],
      [1, 'efface', 'E2'],
      [2, 'coupe', 'A1:A3'],
      [2, 'ouvre', '1'],
      [2, 'colle', 'E1'],
      { E1: '60', 'B!E2': '20' },
      [1, 'annule'],
      { E2: '21' },
      [1, 'annule'],
      [1, 'annule'],
      { E1: '', E2: '' },
    ],
    'des cases descendues d’un rang, les unes sur les autres': [
      [1, 'tape', 'E1', '=A5*2+A6'],
      [2, 'coupe', 'A5:A6'],
      [2, 'colle', 'A6'],
      { A5: '', A6: '50', A7: '60', E1: '160' },
      [1, 'annule'],
      { E1: '' },
      [1, 'rétablit'],
      { E1: '160' },
    ],
    'une formule retapée ailleurs sur la nouvelle place, elle, reste': [
      [1, 'tape', 'E5', '=A5*3'],
      [2, 'tape', 'E5', '=C8*3'],
      [1, 'annule'],
      { E5: '0' },
    ],
    'ce qu’elle lisait a changé sans bouger : elle reste': [
      [1, 'tape', 'E5', '=A6+1'],
      [1, 'tape', 'E5', '=A5*3'],
      {
        ensemble: [
          ['coupe', 'A5'],
          ['colle', 'C8'],
          ['tape', 'A6', '7'],
        ],
      },
      [1, 'annule'],
      { E5: '150' },
    ],
    'une somme remplacée puis reprise, la formule n’étant plus à l’écran': [
      [1, 'tape', 'E6', '=SUM(A1:A3)'],
      [1, 'tape', 'E6', '12'],
      [2, 'coupe', 'A1:A3'],
      [2, 'colle', 'H1'],
      [1, 'annule'],
      { E6: '60', H1: '10' },
      [1, 'annule'],
      [1, 'rétablit'],
      { E6: '60' },
    ],
    'une case divisée par le total qui la contient': [
      [2, 'tape', 'E1', '=A5/SUM(A1:A6)'],
      [1, 'tape', 'E8', '=A5*3'],
      [2, 'coupe', 'A5'],
      [2, 'colle', 'C8'],
      [1, 'annule'],
      { E8: '', C8: '50' },
      [1, 'rétablit'],
      { E8: '150' },
    ],
    'd’autres gestes d’ici dans la pile : étendue, ligne, fusion et feuille renommée': [
      [1, 'tape', 'H8', '=SEQUENCE(2)'],
      [1, 'fusionne', 'G9:G10'],
      [1, 'ouvre', '1'],
      [1, 'renomme', 'Lot 2'],
      [1, 'ouvre', '0'],
      [1, 'tape', 'E5', '=A5*3'],
      [1, 'ajoute une ligne', 'A2'],
      { E6: '150', H9: '1' },
      [2, 'coupe', 'A6'],
      [2, 'colle', 'C9'],
      [1, 'annule'],
      { E5: '150', C8: '50' },
      [1, 'annule'],
      { E5: '', H9: '2' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { E6: '150', C9: '50' },
    ],
  },
  'GES-05 : cases coupées puis collées dans une autre feuille': {
    'celles que des formules lisent depuis les deux feuilles': [
      [2, 'coupe', 'A1:A3'],
      [2, 'ouvre', '1'],
      [2, 'colle', 'E1'],
      { D1: '20', D6: '150', 'B!E1': '10', 'B!D1': '20', 'B!D6': '150' },
      [2, 'annule'],
      { A1: '10', D1: '20', 'B!E1': '', 'B!D1': '20' },
      [2, 'rétablit'],
      [1, 'ouvre', '1'],
      [1, 'tape', 'E1', '100'],
      { D1: '200', 'B!D1': '200' },
      [1, 'annule'],
      { D1: '20', 'B!D1': '20' },
    ],
    'toute la plage d’une somme, puis ramenée': [
      [1, 'coupe', 'A1:A6'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'F2'],
      { D6: '210', 'B!D6': '210' },
      [2, 'ouvre', '1'],
      [2, 'tape', 'F2', '110'],
      { D6: '310', 'B!D6': '310', 'B!D1': '220' },
      [1, 'coupe', 'F2:F7'],
      [1, 'ouvre', '0'],
      [1, 'colle', 'A1'],
      [1, 'tape', 'A2', '0'],
      { D6: '290', 'B!D6': '290', 'B!D1': '220' },
    ],
    'avec les formules qui les lisent, dont une nomme sa feuille': [
      [1, 'tape', 'E1', '=A!A1*3'],
      [1, 'tape', 'E2', '=A1+A5+SUM(A1:A3)+SUM(A1:A5)'],
      [1, 'tape', 'E8', '=A!A1*4'],
      [1, 'coupe', 'A1:E3'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'F1'],
      [1, 'tape', 'F1', '7'],
      { E8: '28', 'B!I1': '14', 'B!J1': '21', 'B!J2': '204', 'B!D1': '14' },
      [1, 'annule'],
      [1, 'annule'],
      { A1: '10', E1: '30', E2: '270', E8: '40', 'B!D1': '20', 'B!I1': '' },
      [1, 'rétablit'],
      [2, 'ouvre', '1'],
      [2, 'tape', 'F1', '8'],
      { E8: '32', 'B!I1': '16', 'B!J1': '24', 'B!J2': '206', 'B!D1': '16' },
    ],
    'une formule étendue sans les cases qu’elle lit, puis annulée': [
      [1, 'tape', 'E1', '=A1:A3*2'],
      [1, 'coupe', 'E1:E3'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'F2'],
      { E1: '', 'B!F2': '20', 'B!F4': '60' },
      [1, 'annule'],
      { E1: '20', E3: '60', 'B!F2': '' },
      [1, 'rétablit'],
      [2, 'tape', 'A2', '9'],
      { 'B!F3': '18' },
    ],
    'une formule sans les cases qu’elle lit, puis annulée': [
      [1, 'tape', 'G3', '7'],
      [1, 'tape', 'E1', '=G3*2'],
      [1, 'tape', 'E3', '100'],
      [1, 'coupe', 'E1:E3'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'G1'],
      { E1: '', 'B!G1': '14', 'B!G3': '100' },
      [1, 'annule'],
      { E1: '14', E3: '100', 'B!G1': '' },
      [1, 'rétablit'],
      { E1: '', 'B!G1': '14' },
      [1, 'annule'],
      [2, 'tape', 'G3', '8'],
      { E1: '16' },
    ],
    'une formule, puis annulée après une ligne ajoutée dans chaque feuille': [
      [1, 'tape', 'E1', '=A1*2'],
      [1, 'coupe', 'E1'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'F2'],
      [2, 'ajoute une ligne', 'A1'],
      [2, 'ouvre', '1'],
      [2, 'ajoute une ligne', 'A1'],
      { 'B!F3': '20' },
      [1, 'annule'],
      { A2: '10', E2: '20', 'B!F3': '' },
      [1, 'rétablit'],
      { E2: '', 'B!F3': '20' },
    ],
    'puis la feuille d’arrivée renommée': [
      [1, 'coupe', 'A1:A3'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'F1'],
      [1, 'renomme', 'Lot 2'],
      [2, 'ouvre', '0'],
      [2, 'tape', 'H9', '5'],
      { D1: '20', D3: '60', H9: '5' },
      [2, 'ouvre', '1'],
      [2, 'tape', 'F1', '11'],
      { D1: '22', 'Lot 2!F1': '11' },
    ],
    'les gestes d’avant suivent ce qu’un autre change ensuite': [
      [1, 'tape', 'G9', 'x'],
      [1, 'coupe', 'A5'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'F2'],
      [1, 'ouvre', '0'],
      [1, 'tape', 'H9', 'y'],
      [2, 'ajoute une ligne', 'A1'],
      { G10: 'x', H10: 'y' },
      [1, 'annule'],
      { H10: '' },
      [1, 'annule'],
      { A6: '50', 'B!F2': '' },
      [1, 'annule'],
      { G10: '', A6: '50' },
    ],
  },
  'ANN-30 : lignes et colonnes changées ici puis ailleurs, dans la même feuille': {
    'une ligne retirée ici, une autre ajoutée au-dessus': [
      [1, 'tape', 'E5', '=A5*3'],
      [1, 'retire la ligne', 'A3'],
      [2, 'ajoute une ligne', 'A1'],
      { A2: '10', A4: '40', E5: '150' },
      [1, 'annule'],
      { A4: '30', B4: 'A3', D4: '60', E6: '150' },
      [1, 'annule'],
      { A4: '30', E6: '' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { A4: '40', E5: '150' },
      [1, 'annule'],
      { A4: '30', E6: '150' },
    ],
    'une ligne ajoutée et remplie ici, une autre retirée au-dessous': [
      [1, 'ajoute une ligne', 'A3'],
      [1, 'tape', 'A3', '25'],
      [2, 'retire la ligne', 'A5'],
      { A3: '25', A4: '30', A5: '50', D6: '195' },
      [1, 'annule'],
      { A3: '', D6: '170' },
      [1, 'annule'],
      { A3: '30', A4: '50', D5: '170' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { A3: '25', D6: '195' },
    ],
    'une ligne retirée ici, ses voisines des deux côtés retirées ensuite': [
      [1, 'retire la ligne', 'A3'],
      [2, 'retire la ligne', 'A2'],
      [2, 'retire la ligne', 'A2'],
      { A1: '10', A2: '50' },
      [1, 'annule'],
      { A1: '10', A2: '30', A3: '50' },
      [1, 'rétablit'],
      { A2: '50' },
    ],
    'la ligne ajoutée ici, retirée ailleurs : le geste d’avant se défait': [
      [1, 'tape', 'E5', 'ICI'],
      [1, 'ajoute une ligne', 'A3'],
      [2, 'retire la ligne', 'A3'],
      { A3: '30', E5: 'ICI' },
      [1, 'annule'],
      { A3: '30', E5: '' },
    ],
    'deux lignes retirées l’une après l’autre, une troisième ajoutée entre elles': [
      [1, 'retire la ligne', 'A2'],
      [1, 'retire la ligne', 'A4'],
      { A1: '10', A2: '30', A3: '40', A4: '60' },
      [2, 'ajoute une ligne', 'A3'],
      [1, 'annule'],
      { A2: '30', A3: '', A4: '40', A5: '50', A6: '60' },
      [1, 'annule'],
      { A1: '10', A2: '20', A3: '30', A4: '', A5: '40', A6: '50' },
    ],
    'une colonne retirée ici, une autre ajoutée avant': [
      [1, 'retire la colonne', 'B1'],
      [2, 'ajoute une colonne', 'A1'],
      { B2: '20', D2: '40' },
      [1, 'annule'],
      { B2: '20', C2: 'A2', E2: '40' },
      [1, 'rétablit'],
      { B2: '20', C2: '', D2: '40' },
    ],
    'une ligne retirée ici, la liste des statuts reposée sur les autres': [
      [1, 'tape', 'C2', 'En cours'],
      [1, 'retire la ligne', 'A3'],
      {
        recue: [
          { op: 'lignes.supprimer', feuille: 'a', ids: ['al4'] },
          STATUTS,
          ecrire({ D6: { v: '140', f: '=SUM(A1:A4)' } }),
          ecrire({ D4: { t: 'e', v: '#REF!', f: '=#REF!*2' }, D6: { v: '140', f: '=SUM(A!A1:A4)' } }, 'b'),
        ],
      },
      { A3: '50', C2: 'En cours' },
      [1, 'annule'],
      { A3: '30', A4: '50', C2: 'En cours' },
      [1, 'annule'],
      { C2: '' },
    ],
    'une feuille renommée ailleurs, que lit une formule tapée ici': [
      [1, 'tape', 'E5', '=B!A2+1'],
      [2, 'ouvre', '1'],
      [2, 'renomme', 'Bis'],
      { E5: '21' },
      [1, 'annule'],
      { E5: '' },
      [1, 'rétablit'],
      { E5: '21' },
    ],
  },
  'ANN-31 : plusieurs gestes de l’autre poste, reçus d’un coup': {
    'formule changée, puis une ligne ajoutée': [
      [1, 'tape', 'E5', '=A5*3'],
      {
        ensemble: [
          ['tape', 'E5', '=A5*4'],
          ['ajoute une ligne', 'A1'],
        ],
      },
      { E6: '200' },
      [1, 'annule'],
      { E6: '200' },
      [1, 'rétablit'],
      { E6: '200' },
    ],
    'une ligne ajoutée, puis la formule remplacée par une valeur': [
      [1, 'tape', 'E5', '=A5*3'],
      {
        ensemble: [
          ['ajoute une ligne', 'A1'],
          ['tape', 'E6', '42'],
        ],
      },
      { E6: '42' },
      [1, 'annule'],
      { E6: '42' },
    ],
    'valeur changée puis remise comme elle était : elle est à l’autre': [
      [1, 'tape', 'E3', 'ICI'],
      {
        ensemble: [
          ['tape', 'E3', 'AILLEURS'],
          ['tape', 'E3', 'ICI'],
        ],
      },
      [1, 'annule'],
      { E3: 'ICI' },
    ],
    'formule changée puis remise comme elle était : elle est à l’autre': [
      [1, 'tape', 'E5', '=A5*3'],
      {
        ensemble: [
          ['tape', 'E5', '=A5*4'],
          ['tape', 'E5', '=A5*3'],
          ['ajoute une ligne', 'A1'],
        ],
      },
      { E6: '150' },
      [1, 'annule'],
      { E6: '150' },
    ],
    'lignes retirées ici, une formule changée puis une ligne ajoutée': [
      [1, 'retire la ligne', 'A8'],
      [1, 'retire la ligne', 'A2'],
      {
        ensemble: [
          ['tape', 'D3', '=A3*7'],
          ['ajoute une ligne', 'A1'],
        ],
      },
      { D4: '280' },
      [1, 'annule'],
      { A3: '20', D5: '280' },
      [1, 'annule'],
      { D5: '280' },
    ],
    'une ligne retirée ici, une valeur tapée après une ligne ajoutée': [
      [1, 'retire la ligne', 'A2'],
      {
        ensemble: [
          ['ajoute une ligne', 'A1'],
          ['tape', 'D4', '777'],
        ],
      },
      { D4: '777' },
      [1, 'annule'],
      { A3: '20', D5: '777' },
    ],
    'formule changée, puis la feuille qu’elle lit renommée': [
      [1, 'tape', 'E5', '=B!A2+1'],
      {
        ensemble: [
          ['tape', 'E5', '=B!A2+500'],
          ['ouvre', '1'],
          ['renomme', 'Bis'],
        ],
      },
      { E5: '520' },
      [1, 'annule'],
      { E5: '520' },
    ],
    'formule décalée par deux lignes ajoutées : Ctrl+Z la défait': [
      [1, 'tape', 'E5', '=A5*3'],
      {
        ensemble: [
          ['ajoute une ligne', 'A1'],
          ['ajoute une ligne', 'A1'],
          ['gras', 'B7'],
        ],
      },
      { E7: '150' },
      [1, 'annule'],
      { E7: '' },
      [1, 'rétablit'],
      { E7: '150' },
    ],
  },
  'ANN-37 : retiré puis rendu avant que l’envoi parte': {
    'une ligne que lisent une case, un total et une autre feuille': [
      [1, 'tape', 'E1', '=A6*3'],
      [1, 'tape', 'E2', '=SUM(A2:A6)'],
      {
        trait: [['retire la ligne', 'A6'], ['annule']],
      },
      { E1: '180', E2: '200', D6: '210', 'B!D6': '210' },
      [2, 'tape', 'A6', '100'],
      { E1: '300', E2: '240', D6: '250', 'B!D6': '250' },
    ],
    'des lignes retirées, rendues, retirées et rendues encore': [
      [1, 'tape', 'E1', '=A3*3'],
      { trait: [['retire la ligne', 'A3:A4'], ['annule'], ['rétablit'], ['annule']] },
      { E1: '90', 'B!D3': '60', 'B!D4': '80', 'B!D6': '210' },
    ],
    'une colonne': [
      [1, 'tape', 'E1', '=SUM(A2:B2)'],
      {
        trait: [['retire la colonne', 'A1'], ['annule']],
      },
      { E1: '20', D2: '40', D6: '210', 'B!D2': '40', 'B!D6': '210' },
    ],
    'une ligne que lit une formule étendue': [
      [1, 'tape', 'F1', '=A3:A4*2'],
      {
        trait: [['retire la ligne', 'A3:A4'], ['annule']],
      },
      { F1: '60', F2: '80' },
    ],
    'une ligne ajoutée, une autre retirée puis rendue': [
      [1, 'tape', 'E1', '=A5*3'],
      { trait: [['ajoute une ligne', 'A3'], ['retire la ligne', 'A6'], ['annule'], ['annule']] },
      { E1: '150', 'B!D4': '80', 'B!D6': '210' },
    ],
    'une feuille que lit l’autre': [
      [1, 'tape', 'E1', '=B!A2*3'],
      [1, 'ouvre', '1'],
      { trait: [['retire la feuille'], ['annule']] },
      { E1: '60', 'B!D2': '40' },
    ],
    'une formule retapée à l’identique après une ligne ajoutée': [
      [1, 'tape', 'E8', '=A3*3'],
      {
        trait: [
          ['ajoute une ligne', 'A3'],
          ['tape', 'E9', '=A3*3'],
        ],
      },
      { E9: '0' },
      [2, 'tape', 'A3', '5'],
      { E9: '15' },
    ],
  },
  'ANN-40 : dernière ligne ou dernière colonne retirée ici, sa voisine retirée puis rendue ailleurs': {
    'la ligne porte un total, un autre total la lit': [
      [1, 'tape', 'A9', '90'],
      [1, 'tape', 'A10', '100'],
      [1, 'tape', 'E10', '=SUM(A1:A10)'],
      [1, 'tape', 'E1', '=SUM(A8:A10)'],
      [1, 'retire la ligne', 'A10'],
      [2, 'retire la ligne', 'A9'],
      [2, 'annule'],
      { A9: '90', A10: '' },
      [1, 'annule'],
      { A9: '90', A10: '100', E1: '190', E10: '400' },
      [1, 'rétablit'],
      { A9: '90', A10: '' },
    ],
    'le total qu’elle porte lisait la ligne rendue : elle revient quand même': [
      [1, 'tape', 'A10', '100'],
      [1, 'tape', 'E10', '=SUM(A1:A4)'],
      [1, 'retire la ligne', 'A10'],
      [2, 'retire la ligne', 'A4'],
      [2, 'annule'],
      [1, 'annule'],
      { A4: '40', A10: '100' },
    ],
    'une colonne et le total qui la lit': [
      [1, 'tape', 'E1', '5'],
      [1, 'tape', 'A10', '=SUM(C1:E1)'],
      { A10: '25' },
      [1, 'retire la colonne', 'E1'],
      [2, 'retire la colonne', 'D1'],
      [2, 'annule'],
      { D1: '20', E1: '' },
      [1, 'annule'],
      { D1: '20', E1: '5', A10: '25' },
    ],
    'une saisie d’avant, dont le total finit là, se défait encore': [
      [1, 'tape', 'E1', '=SUM(A1:A4)'],
      [2, 'retire la ligne', 'A4'],
      [2, 'annule'],
      [1, 'annule'],
      { A4: '40', E1: '' },
    ],
  },
  'ANN-41 : ce que lisait une formule d’avant un geste d’ici, retiré puis rendu ailleurs': {
    'la formule qu’une saisie a remplacée lisait cette ligne': [
      [1, 'tape', 'E1', '=A3*2'],
      [1, 'tape', 'E1', '5'],
      [2, 'retire la ligne', 'A3'],
      [2, 'annule'],
      [1, 'annule'],
      { E1: '60' },
    ],
    'elle finissait sur cette ligne': [
      [1, 'tape', 'E1', '=SUM(A3:A4)'],
      [1, 'tape', 'E1', '5'],
      [2, 'retire la ligne', 'A4'],
      [2, 'annule'],
      [1, 'annule'],
      { E1: '70' },
    ],
    'deux lignes retirées une à une, un geste d’ici entre les deux': [
      [1, 'tape', 'E1', '=SUM(A3:A4)'],
      [1, 'tape', 'E1', '5'],
      [2, 'retire la ligne', 'A4'],
      [1, 'tape', 'E2', 'ICI'],
      [2, 'retire la ligne', 'A3'],
      [2, 'annule'],
      [2, 'annule'],
      [1, 'annule'],
      [1, 'annule'],
      { E1: '70', E2: '' },
    ],
    'une colonne': [
      [1, 'tape', 'C1', '5'],
      [1, 'tape', 'E1', '=C1+D1'],
      [1, 'tape', 'E1', '0'],
      [2, 'retire la colonne', 'D1'],
      [2, 'annule'],
      [1, 'annule'],
      { E1: '25' },
    ],
    'une saisie défaite, à rétablir': [
      [1, 'tape', 'E1', '=SUM(A3:A4)'],
      [1, 'annule'],
      [2, 'retire la ligne', 'A3'],
      [2, 'annule'],
      [1, 'rétablit'],
      { E1: '70' },
    ],
    'une ligne ajoutée ici juste après': [
      [1, 'tape', 'E1', '=SUM(A3:A4)'],
      [1, 'ajoute une ligne', 'A6'],
      [2, 'retire la ligne', 'A3'],
      [2, 'annule'],
      [1, 'annule'],
      { E1: '70', A6: '60' },
    ],
  },
  'ANN-32 : une case reçue en plusieurs fois': {
    'son contenu, puis sa mise en forme': [
      [1, 'tape', 'E3', 'ICI'],
      [2, 'tape', 'E3', 'AILLEURS'],
      [2, 'gras', 'E3'],
      [1, 'annule'],
      { E3: 'AILLEURS gras' },
      [1, 'rétablit'],
      { E3: 'AILLEURS gras' },
    ],
    'son contenu, puis une note, entre deux gestes d’ici': [
      [1, 'gras', 'E3'],
      [2, 'tape', 'E3', 'AILLEURS'],
      [1, 'tape', 'E4', 'ICI'],
      [2, 'note', 'E3', 'Vu'],
      { E3: 'AILLEURS gras note Vu' },
      [1, 'annule'],
      { E3: 'AILLEURS gras note Vu', E4: '' },
      [1, 'annule'],
      { E3: 'AILLEURS note Vu' },
    ],
    'sa mise en forme, puis son contenu': [
      [1, 'tape', 'E3', 'ICI'],
      [2, 'gras', 'E3'],
      [2, 'tape', 'E3', 'AILLEURS'],
      [1, 'annule'],
      { E3: 'AILLEURS gras' },
    ],
  },
  'ANN-33 : geste devenu sans effet': {
    'la ligne d’une saisie faite au loin, retirée ailleurs : Ctrl+Z défait la saisie d’avant': [
      [1, 'tape', 'E3', 'ICI'],
      [1, 'tape', 'P38', 'LOIN'],
      [2, 'retire la ligne', 'A38'],
      [1, 'annule'],
      { E3: '' },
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
      { E6: '#SPILL!', E7: '#SPILL!', E8: '1', E10: '3' },
      [1, 'annule'],
      { E6: '1', E7: '2', E8: '3' },
      [2, 'gras', 'A1'],
      [1, 'rétablit'],
      { E6: '#SPILL!', E7: '#SPILL!', E8: '1', E10: '3' },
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
  'ETE-05 : formule étendue dans la langue de l’éditeur': {
    'à virgule décimale, une de ses cases coupée, puis d’autres gestes': [
      [1, 'tape', 'E1', '=A1:A3*1.2'],
      [1, 'coupe', 'E2'],
      [1, 'colle', 'C5'],
      { E1: '12', E2: '24', E3: '36', C5: '24' },
      [1, 'tape', 'C8', 'APRES'],
      [1, 'annule'],
      [1, 'annule'],
      { E1: '12', E2: '24', E3: '36', C5: '', C8: '' },
    ],
    'à plusieurs arguments, coupée vers une autre feuille puis défaite': [
      [1, 'tape', 'E1', '=SEQUENCE(3,1,5,0.5)'],
      [1, 'coupe', 'E1'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'E1'],
      { E1: '', E3: '', 'B!E1': '5', 'B!E2': '5.5', 'B!E3': '6' },
      [1, 'annule'],
      { E1: '5', E2: '5.5', E3: '6', 'B!E1': '' },
    ],
    'qui change de taille avec ce qu’elle lit, ici puis ailleurs': [
      [1, 'tape', 'E1', '=FILTER(A1:A4,A1:A4>15)'],
      { E1: '20', E3: '40', E4: '' },
      [1, 'tape', 'A1', '90'],
      { E1: '90', E4: '40' },
      [2, 'tape', 'A2', '1'],
      { E1: '90', E2: '30', E3: '40', E4: '' },
      [1, 'annule'],
      { E1: '30', E2: '40', E3: '' },
      [1, 'rétablit'],
      { E1: '90', E3: '40', E4: '' },
    ],
    'gênée, puis libérée par l’autre': [
      [1, 'tape', 'E2', 'OCCUPE'],
      [1, 'tape', 'E1', '=SEQUENCE(3,1,0.5)'],
      { E1: '#SPILL!', E2: 'OCCUPE' },
      [2, 'efface', 'E2'],
      { E1: '0.5', E2: '1.5', E3: '2.5' },
    ],
    'dans une case au format Texte': [
      [1, 'tape', 'E1', '=A1:A3*1.2'],
      [1, 'met au format Texte', 'E1'],
      [1, 'coupe', 'E2'],
      [1, 'colle', 'C5'],
      { E1: '12', E2: '24', E3: '36', C5: '24' },
      [1, 'efface', 'E1'],
      { E1: '', E2: '', E3: '' },
      [1, 'annule'],
      { E1: '12', E2: '24', E3: '36' },
    ],
  },
  'FOR-18 : saisie dans la langue de l’éditeur': {
    'fonctions imbriquées, seuils et arrondis': [
      [1, 'tape', 'E1', '=(ROUND(IF(A1>0,A1*1.234,(A1+2)),1))'],
      [1, 'tape', 'E2', '=(IF(AND(A1>5,A2<=20.5),MAX(A1,A2)*1.5,0))'],
      { E1: '12.3', E2: '30' },
      [2, 'tape', 'A1', '7,5'],
      { A1: '7.5', E1: '9.3', E2: '30' },
    ],
    'nombres, pourcentage et date, coupés puis rendus': [
      [1, 'tape', 'E1', '12,5'],
      [1, 'tape', 'E2', '1 234,56'],
      [1, 'tape', 'E3', '12,5 %'],
      [1, 'tape', 'E4', '28/12/2026'],
      { E1: '12.5', E2: '1234.56', E3: '0.125', E4: '46384' },
      [2, 'coupe', 'E1:E4'],
      [2, 'colle', 'C1'],
      { C1: '12.5', C2: '1234.56', C3: '0.125', C4: '46384', E1: '' },
      [2, 'annule'],
      { E1: '12.5', E2: '1234.56', E3: '0.125', E4: '46384' },
    ],
    'une formule à virgule recopiée vers le bas et à droite': [
      [1, 'tape', 'C1', '=A1*2.5'],
      [1, 'recopie', 'C1:C4'],
      [1, 'recopie à droite', 'C1:E4'],
      { C1: '25', C4: '100', E1: '62.5', E4: '250' },
      [1, 'annule'],
      { C4: '100', E1: '' },
    ],
  },
  'ETE-07 : formule matricielle fixe, dans la langue de l’éditeur': {
    'recopiée à droite, défaite, refaite, dans une case au format Texte': [
      [1, 'tape en matrice', 'C1:C3', '=A1:A3*1.5'],
      { C1: '15', C2: '30', C3: '45' },
      [1, 'met au format Texte', 'C1:C3'],
      [1, 'recopie à droite', 'C1:E3'],
      { C1: '15', E1: '22.5', E2: '45', E3: '67.5' },
      [1, 'annule'],
      { C1: '15', E1: '', E3: '' },
      [1, 'rétablit'],
      { E1: '22.5', E3: '67.5' },
    ],
    'recopiée vers le bas, avec plusieurs arguments': [
      [1, 'tape en matrice', 'E1', '=SUM(IF(A1:A3>15,1.5,0))'],
      { E1: '3' },
      [1, 'recopie', 'E1:E2'],
      { E1: '3', E2: '4.5' },
      [2, 'efface', 'E1'],
      { E1: '', E2: '4.5' },
    ],
    'effacée puis rendue, ce qu’elle lit changé ailleurs': [
      [1, 'tape en matrice', 'E1:E3', '=A1:A3*1.5'],
      [1, 'efface', 'E1:E3'],
      [1, 'annule'],
      { E1: '15', E3: '45' },
      [2, 'tape', 'A1', '100'],
      { E1: '150', E2: '30' },
    ],
  },
  'ETE-06 : cases qu’une formule étendue quitte ou retrouve': {
    'un total qui lit sa suite, sa première case coupée': [
      [1, 'tape', 'E1', SUITE],
      [1, 'tape', 'D8', '=E2*10'],
      { D8: '20' },
      [1, 'coupe', 'E1'],
      [1, 'colle', 'C1'],
      { C1: '1', C3: '3', E2: '', D8: '0' },
      [1, 'annule'],
      { E2: '2', D8: '20' },
    ],
    'un total qui lit sa suite, elle part vers une autre feuille': [
      [1, 'tape', 'E1', SUITE],
      [1, 'tape', 'D8', '=E3*10'],
      [1, 'coupe', 'E1:E2'],
      [1, 'ouvre', '1'],
      [1, 'colle', 'E1'],
      { D8: '0', 'B!E3': '3' },
    ],
    'une case vidée par l’autre, entre annuler et rétablir': [
      [1, 'tape', 'D8', '=SUM(E1:E3)'],
      [1, 'tape', 'E2', SUITE],
      [1, 'tape', 'E1', SUITE],
      { E1: '#SPILL!', E2: '1' },
      [2, 'efface', 'E2'],
      { E1: '1', E2: '2', E3: '3', D8: '6' },
      [1, 'annule'],
      [1, 'annule'],
      { E1: '', E2: '', D8: '0' },
      [1, 'rétablit'],
      [1, 'rétablit'],
      { E1: '1', E2: '2', E3: '3', D8: '6' },
    ],
    'deux qui se gênent : la même garde la place à la réouverture': [
      [1, 'tape', 'D8', '=SEQUENCE(1,2)'],
      [1, 'tape', 'E7', '=SEQUENCE(2)'],
      { D8: '1', E8: '2', E7: '#SPILL!' },
    ],
  },
  'ETE-08 : formules étendues qui se disputent des cases': {
    'une formule tapée dans une étendue': [
      [1, 'tape', 'E3', '=SEQUENCE(3,1,0.5,1.5)'],
      { E3: '0.5', E4: '2', E5: '3.5' },
      [2, 'tape', 'E4', '=A1*2'],
      { E3: '#SPILL!', E4: '20', E5: '' },
      [2, 'annule'],
      { E3: '0.5', E4: '2', E5: '3.5' },
    ],
    'une étendue tapée sans place dans la dernière case d’une autre, puis libérée par l’autre poste': [
      [1, 'tape', 'E5', '=SEQUENCE(3,1,0.5,1.5)'],
      [1, 'tape', 'E8', 'texte'],
      [1, 'tape', 'E7', '=SEQUENCE(2,1,0.5,1.5)'],
      { E5: '#SPILL!', E6: '', E7: '#SPILL!', E8: 'texte' },
      [2, 'efface', 'E8'],
      { E5: '#SPILL!', E6: '', E7: '0.5', E8: '2' },
    ],
    'deux gênées par la même case : la première de la feuille prend la place, sur tous les postes': [
      [2, 'tape', 'E5', 'texte'],
      [1, 'tape', 'C5', '=SEQUENCE(1,3,0.5,1.5)'],
      [1, 'tape', 'E3', '=SEQUENCE(3,1,0.5,1.5)'],
      { C5: '#SPILL!', E3: '#SPILL!' },
      [2, 'efface', 'E5'],
      { C5: '#SPILL!', D5: '', E3: '0.5', E4: '2', E5: '3.5' },
      [1, 'annule'],
      { C5: '0.5', D5: '2', E3: '', E5: '3.5' },
      [1, 'rétablit'],
      { C5: '0.5', D5: '2', E3: '#SPILL!', E5: '3.5' },
    ],
    'un texte annulé et rétabli sur la place d’une formule tapée ailleurs': [
      [1, 'tape', 'E5', 'texte'],
      [2, 'tape', 'C5', '=SEQUENCE(1,3,0.5,1.5)'],
      { C5: '#SPILL!', E5: 'texte' },
      [1, 'annule'],
      { C5: '0.5', D5: '2', E5: '3.5' },
      [1, 'rétablit'],
      { C5: '#SPILL!', D5: '', E5: 'texte' },
      [1, 'annule'],
      { C5: '0.5', D5: '2', E5: '3.5' },
    ],
    'trois en chaîne, chacune mesurée sur la précédente': [
      [1, 'tape', 'E1', '=SEQUENCE(A1/10)'],
      [1, 'tape', 'F1', '=SEQUENCE(COUNT(E1:E9)+1)'],
      [1, 'tape', 'G1', '=SEQUENCE(COUNT(F1:F9)+1)'],
      [2, 'tape', 'A1', '30'],
      { E3: '3', F4: '4', G5: '5' },
      [2, 'annule'],
      { E1: '1', E2: '', F2: '2', F3: '', G3: '3', G4: '' },
    ],
  },
  'ETE-09 : étendue récrite, copiée ou libérée, puis une source change': {
    'une ligne ajoutée au-dessus récrit sa formule': [
      [1, 'tape', 'E3', '=A3:A5*1.5'],
      [1, 'ajoute une ligne', 'A2'],
      { E3: '', E4: '45', E6: '75' },
    ],
    'gênée, libérée puis effacée : la suivante prend sa place et se calcule': [
      [1, 'tape', 'F3', 'texte'],
      [1, 'tape', 'E3', '=SEQUENCE(1,3)'],
      [1, 'efface', 'F3'],
      [1, 'efface', 'E3'],
      [1, 'tape', 'E1', '=SEQUENCE(4)'],
      [1, 'tape', 'G1', '=E1:E3*2.5'],
      { G1: '2.5', G2: '5', G3: '7.5' },
      [1, 'tape', 'E3', '100'],
      { E1: '#SPILL!', E2: '', E3: '100', G3: '250' },
      [2, 'tape', 'A8', '1'],
      { E1: '#SPILL!', G3: '250' },
    ],
    'collée, annulée puis rétablie, elle suit encore son résultat': [
      [1, 'tape', 'H1', '3'],
      [1, 'tape', 'E1', '=SEQUENCE($H$1)'],
      [1, 'copie', 'E1:E3'],
      [1, 'colle', 'G5'],
      [1, 'annule'],
      { G5: '', G7: '' },
      [1, 'rétablit'],
      { G5: '1', G7: '3' },
      [2, 'tape', 'H1', '4'],
      { E4: '4', G8: '4' },
    ],
    'une copie de sa première case glissée ailleurs': [
      [1, 'tape', 'E1', '=SEQUENCE(3)'],
      [1, 'glisse une copie', 'E1', 'G5'],
      { E1: '1', E3: '3', G5: '1', G7: '3' },
      [1, 'annule'],
      { E1: '1', E3: '3', G5: '', G7: '' },
    ],
    'recopiée vers le bas : chaque copie s’étend si elle le peut': [
      [1, 'tape', 'F1', '=SEQUENCE(2,2)'],
      [1, 'recopie', 'F1:G3'],
      { F1: '#SPILL!', F2: '#SPILL!', F3: '1', G3: '2', F4: '3', G4: '4' },
      [1, 'annule'],
      { F1: '1', G1: '2', F2: '3', G2: '4', F3: '', G4: '' },
    ],
  },
  'ETE-10 : étendues tapées au même moment, reçues ensemble': {
    'la formule d’ici reprend sa place sur celle d’ailleurs': [
      [1, 'tape', 'D8', '=SEQUENCE(1,2)'],
      {
        recue: [
          ecrire({
            E7: { v: '50', f: DOUBLES, s: { mat: '4x1d' } },
            E8: { f: DOUBLES },
            E9: { f: DOUBLES },
            E10: { f: DOUBLES },
          }),
          ecrire({ D8: { v: '1', f: PAIRE, s: { mat: '1x2d' } }, E8: { v: '2', f: PAIRE } }),
        ],
      },
      { D8: '1', E7: '#SPILL!', E8: '2', E9: '', E10: '' },
      [1, 'efface', 'D8'],
      { D8: '', E7: '50', E8: '75', E9: '100', E10: '125' },
    ],
    'celle d’ailleurs reste sur celle d’ici': [
      [1, 'tape', 'E7', '=A2:A5*2.5'],
      {
        recue: [
          ecrire({ D8: { v: '1', f: PAIRE, s: { mat: '1x2d' } }, E8: { v: '2', f: PAIRE } }),
          ecrire({
            E7: { v: '50', f: DOUBLES, s: { mat: '4x1d' } },
            E8: { v: '75', f: DOUBLES },
            E9: { v: '100', f: DOUBLES },
            E10: { v: '125', f: DOUBLES },
          }),
        ],
      },
      { D8: '#SPILL!', E7: '50', E8: '75', E9: '100', E10: '125' },
      [2, 'tape', 'A3', '0'],
      { D8: '#SPILL!', E7: '50', E8: '0' },
    ],
  },
  'ETE-11 : ligne ou colonne au milieu d’une étendue': {
    'une ligne ajoutée, annulée puis rétablie': [
      [1, 'tape', 'E1', '=A1:A4*2'],
      [1, 'ajoute une ligne', 'A3'],
      { E1: '20', E3: '0', E4: '60', E5: '80' },
      [1, 'annule'],
      { E3: '60', E4: '80', E5: '' },
      [1, 'rétablit'],
      { E3: '0', E5: '80' },
      [2, 'tape', 'A3', '7'],
      { E3: '14', E5: '80' },
    ],
    'une ligne retirée, puis la première': [
      [1, 'tape', 'E1', '=A1:A4*2'],
      [1, 'retire la ligne', 'A2'],
      { E1: '20', E2: '60', E3: '80', E4: '' },
      [2, 'retire la ligne', 'A1'],
      { E1: '', E2: '' },
      [2, 'annule'],
      { E1: '20', E2: '60', E3: '80', E4: '' },
    ],
    'une colonne ajoutée puis annulée': [
      [1, 'tape', 'E1', '=SEQUENCE(1,3)'],
      [1, 'ajoute une colonne', 'F1'],
      { E1: '1', F1: '2', G1: '3', H1: '' },
      [1, 'annule'],
      { E1: '1', F1: '2', G1: '3', H1: '' },
    ],
    'une ligne rendue au milieu d’une étendue tapée ailleurs, puis retirée de nouveau': [
      [2, 'retire la ligne', 'A5'],
      [1, 'tape', 'E3', '=A1:A3*1'],
      [1, 'tape', 'H1', '=SUM(E3:E6)'],
      [2, 'annule'],
      { E3: '10', E4: '20', E5: '30', E6: '', H1: '60' },
      [2, 'rétablit'],
      { E3: '10', E5: '30', E6: '' },
      [2, 'annule'],
      [1, 'tape', 'A2', '7'],
      { E4: '7', E6: '', H1: '47' },
    ],
    'une colonne rendue au milieu d’une étendue tapée ailleurs': [
      [2, 'retire la colonne', 'F1'],
      [1, 'tape', 'E3', '=SEQUENCE(2,3)'],
      [2, 'annule'],
      { E3: '1', F3: '2', G3: '3', H3: '', E4: '4', G4: '6', H4: '' },
    ],
    'une valeur rendue sous une étendue tapée ailleurs': [
      [2, 'tape', 'E4', 'x'],
      [2, 'efface', 'E4'],
      [1, 'tape', 'E3', '=A1:A3*1'],
      [2, 'annule'],
      { E3: '10', E4: '20', E5: '30' },
    ],
    'une étendue fixe refuse la ligne, comme dans Excel': [
      [1, 'tape en matrice', 'E1:E3', '=A1:A3*2'],
      [1, 'ajoute une ligne', 'A2'],
      { A2: '20', E1: '20', E2: '40', E3: '60', E4: '' },
    ],
    'une somme validée en matrice reste sur sa case': [
      [1, 'tape', 'E1', '=SEQUENCE(3)'],
      [1, 'tape en matrice', 'E1', '=SUM(A1:A3*2)'],
      { E1: '120', E2: '', E3: '' },
      [1, 'annule'],
      [2, 'tape en matrice', 'E2', '=SUM(A1:A3*2)'],
      { E1: '#SPILL!', E2: '120', E3: '' },
    ],
    'une formule validée en matrice sur plusieurs cases les remplit toutes': [
      [1, 'tape', 'E1', '=SEQUENCE(3)'],
      [1, 'tape en matrice', 'E1:E3', '=A1:A3*2'],
      { E1: '20', E2: '40', E3: '60' },
      [1, 'annule'],
      { E1: '1', E2: '2', E3: '3' },
      [1, 'rétablit'],
      [2, 'tape', 'A2', '7'],
      { E1: '20', E2: '14', E3: '60' },
    ],
  },
  'ETE-12 : cases d’une étendue lues sans la première': {
    'une somme posée avant l’étendue, puis une source change': [
      [1, 'tape', 'H4', '=SUM(E2:E3)'],
      [1, 'tape', 'E1', '=A1:A3*2'],
      { H4: '100' },
      [1, 'tape', 'A2', '7'],
      { E2: '14', E3: '60', H4: '74' },
      [2, 'tape', 'A3', '8'],
      { E2: '14', E3: '16', H4: '30' },
      [2, 'annule'],
      { E3: '60', H4: '74' },
    ],
    'une source triée': [
      [1, 'tape', 'H4', '=SUM(E2:E4)'],
      [1, 'tape', 'E1', '=A1:A4*1.5'],
      { H4: '135' },
      [1, 'trie', 'A1:B6'],
      { E1: '90', E2: '75', E3: '60', E4: '45', H4: '180' },
      [1, 'annule'],
      { E1: '15', E2: '30', E3: '45', E4: '60', H4: '135' },
    ],
    'une étendue fixe dont la source est triée': [
      [1, 'tape en matrice', 'G1:H2', '=TRANSPOSE(A1:A2)'],
      [1, 'trie', 'A1:B6'],
      [1, 'retire la ligne', 'A5'],
      { G1: '60', G2: '60', H1: '50' },
    ],
    'une somme sur la seconde colonne': [
      [1, 'tape', 'H4', '=SUM(F1:F3)'],
      [1, 'tape', 'E1', '=SEQUENCE(3,2,A1)'],
      [2, 'tape', 'A1', '100'],
      { E1: '100', F1: '101', F3: '105', H4: '309' },
    ],
  },
  'ETE-15 : total sur une partie d’une étendue qui s’en va': {
    'sa première case effacée, rendue, puis remplacée par une valeur': [
      [1, 'tape', 'E1', '=A1:A3*2'],
      [1, 'tape', 'H4', '=SUM(E2:E3)'],
      { H4: '100' },
      [1, 'efface', 'E1'],
      { E3: '', H4: '0' },
      [1, 'annule'],
      { E3: '60', H4: '100' },
      [2, 'tape', 'E1', '7'],
      { E1: '7', E2: '', H4: '0' },
    ],
    'remplacée par une formule qui prend d’autres cases': [
      [1, 'tape', 'E1', '=SEQUENCE(1,3)'],
      [1, 'tape', 'H4', '=G1*2'],
      { H4: '6' },
      [1, 'tape', 'E1', '=SEQUENCE(2)'],
      { E2: '2', G1: '', H4: '0' },
      [1, 'annule'],
      { E2: '', G1: '3', H4: '6' },
    ],
  },
  'ETE-13 : formule étendue sans place ou réduite à une valeur': {
    'une ligne ajoutée puis retirée dans sa source la récrit quand même': [
      [1, 'tape', 'G3', '=FILTER(A1:A6,A1:A6>20)'],
      [2, 'tape', 'G5', 'x'],
      { G3: '#SPILL!', G4: '', G6: '' },
      [1, 'ajoute une ligne', 'A2'],
      { G4: '#SPILL!', G6: 'x' },
      [1, 'efface', 'G6'],
      { G4: '30', G5: '40', G6: '50', G7: '60' },
      [2, 'retire la ligne', 'A7'],
      { G4: '30', G5: '40', G6: '50', G7: '' },
    ],
    'une seule valeur pour l’instant, puis plusieurs depuis l’autre poste': [
      [1, 'tape', 'G4', '=IF(A1>5,A1:A3,0)'],
      { G4: '10', G5: '20', G6: '30' },
      [1, 'tape', 'A1', '2'],
      { G4: '0', G5: '', G6: '' },
      [2, 'tape', 'A1', '9'],
      { G4: '9', G5: '20', G6: '30' },
    ],
    'la colonne qu’elle lit, retirée puis rendue': [
      [1, 'tape', 'G5', '=A2:A4*1.5'],
      [1, 'retire la colonne', 'A1'],
      { F5: '#REF!', F6: '' },
      [1, 'annule'],
      { G5: '30', G6: '45', G7: '60' },
      [1, 'rétablit'],
      { F5: '#REF!', F6: '' },
    ],
  },
  'ETE-14 : nom de fonction inconnu dans une formule étendue': {
    'effacée, sa source changée, puis annulé': [
      [1, 'tape', 'E1', '=TOTO(A1:A3)'],
      { E1: '#NAME?', E3: '#NAME?' },
      [1, 'efface', 'E1'],
      [1, 'annule'],
      { E1: '#NAME?', E3: '#NAME?' },
      [2, 'tape', 'A2', '7'],
      [2, 'annule'],
      { E1: '#NAME?', E3: '#NAME?' },
    ],
    'rattrapé par SIERREUR, il garde ses valeurs': [
      [1, 'tape', 'E1', '=IFERROR(TOTO(A1:A3),A1:A3)'],
      { E1: '10', E3: '30' },
      [1, 'efface', 'E1'],
      [1, 'annule'],
      { E1: '10', E3: '30' },
      [1, 'tape', 'A3', '5'],
      { E3: '5' },
      [1, 'annule'],
      { E1: '10', E3: '30' },
    ],
    'reçue d’un autre poste, une somme la lit et une ligne s’ajoute': [
      [1, 'tape', 'E3', '=TOTO(A1:A3)'],
      [1, 'tape', 'H1', '=SUM(E1:F6)'],
      { E3: '#NAME?', H1: '#NAME?' },
      [2, 'ajoute une ligne', 'A7'],
      { E3: '#NAME?', H1: '#NAME?' },
    ],
  },
  'ETE-15 : deux formules étendues, une même case': {
    'la même formule à deux endroits, l’une effacée puis rendue': [
      [1, 'tape', 'F1', CARRE],
      [1, 'tape', 'E2', CARRE],
      { F1: '1', F2: '3', E2: '#SPILL!' },
      [1, 'efface', 'F1'],
      { E2: '1', F2: '2', F3: '4' },
      [1, 'annule'],
      { F1: '1', F2: '3', G2: '4', E2: '#SPILL!', E3: '' },
      [1, 'rétablit'],
      { F1: '', E2: '1', F2: '2', F3: '4' },
    ],
    'la même formule tapée ailleurs, qui garde la place': [
      [1, 'efface', 'D1:D6'],
      [1, 'tape', 'C2', CARRE],
      { C2: '1', D2: '2', D3: '4' },
      {
        recue: [
          ecrire({
            D1: { v: '1', f: CARRE, s: { mat: '2x2d' } },
            E1: { v: '2', f: CARRE },
            D2: { v: '3', f: CARRE },
            E2: { v: '4', f: CARRE },
          }),
        ],
      },
      { D1: '1', E1: '2', D2: '3', E2: '4', C2: '#SPILL!', C3: '', D3: '' },
    ],
    'une étendue fixe coupée par une valeur, puis laissée en valeurs': [
      {
        recue: [
          ecrire({
            E1: { v: '20', f: '=A1:A4*2', s: { mat: '4x1' } },
            E2: { v: '40', f: '=A1:A4*2' },
            E3: { v: '60', f: '=A1:A4*2' },
            E4: { v: '80', f: '=A1:A4*2' },
          }),
        ],
      },
      { E1: '20', E3: '60', E4: '80' },
      { recue: [ecrire({ E3: { v: '5' } }), ecrire({ E1: { v: '20' }, E2: { v: '40' }, E4: { v: '80' } })] },
      { E1: '20', E2: '40', E3: '5', E4: '80' },
    ],
    'remplacée dans le même envoi qu’une valeur écrite au milieu': [
      [1, 'tape', 'G1', '=A1:A4*2'],
      { G1: '20', G4: '80' },
      {
        ensemble: [
          ['tape', 'G3', '5'],
          ['tape', 'G1', '7'],
        ],
      },
      { G1: '7', G2: '', G3: '5', G4: '' },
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
          else if (Array.isArray(un.ensemble)) expect(await classeur.jouerEnsemble(1, un.ensemble), repere).toEqual([]);
          else if (Array.isArray(un.trait)) expect(await classeur.jouerDunTrait(0, un.trait), repere).toEqual([]);
          else {
            const photos = await postes[0].photo();
            const vues = Object.fromEntries(Object.keys(un).map((place) => [place, valeur(photos, place)]));
            expect(vues, repere).toEqual(un);
          }
        }
        expect(await classeur.rouvrir(1), 'rouvert').toEqual([]);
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

/** Formules sur plusieurs cases : en ligne, en colonne ou les deux, de taille variable, à nom inconnu. */
const ETENDUES = [
  '=SEQUENCE(3,1,0.5,1.5)',
  '=SEQUENCE(1,3)',
  '=SEQUENCE(2,2)',
  '=SEQUENCE(COUNT(A1:A6)/2)',
  '=A1:A3*2',
  '=A1:B2',
  '=B!A1:A3*2',
  '=IF(A1:A4>25,A1:A4,0)',
  '=FILTER(A1:A6,A1:A6>20,"rien")',
  '=SORT(A1:A4,1,-1)',
  '=UNIQUE(A1:A5)',
  '=TRANSPOSE(A1:A3)',
  '=IFERROR(TOTO(A1:A3),A1:A3)',
  '=TOTO(A1:A3)',
];

/** Un geste tiré au sort ; copier et couper se finissent par un collage. */
function tirer(alea: () => number, marque: string): PasDunPoste[] {
  const entre = (n: number) => Math.floor(alea() * n);
  const place = (hauteur = 1, colonne = entre(5)) => {
    const ligne = entre(8) + 1;
    const lettre = String.fromCharCode(65 + colonne);
    return `${lettre}${ligne}:${lettre}${ligne + hauteur - 1}`;
  };
  let reste = alea() * TOTAL;
  const [, geste] = TIRAGE.find(([poids]) => (reste -= poids) <= 0) ?? TIRAGE[0];
  if (geste === 'tape') {
    if (entre(2)) return [[geste, place(), marque]];
    if (entre(2)) return [[geste, place(1, 3 + entre(4)), ETENDUES[entre(ETENDUES.length)]]];
    // Somme sur les cases qu'une formule étendue remplit, sans la lire toujours en entier.
    if (!entre(4)) return [[geste, place(1, 7), '=SUM(E2:F6)']];
    const formules = [`=A${entre(8) + 1}*1.5`, `=SUM(A1:A${3 + entre(5)})`, `=B!A${1 + entre(6)}+1`];
    return [[geste, place(1, 3 + entre(2)), formules[entre(3)]]];
  }
  if (geste === 'copie' || geste === 'coupe')
    return [
      [geste, place(1 + entre(2))],
      ...(entre(3) ? [] : [['ouvre', String(entre(2))] as PasDunPoste]),
      ['colle', place()],
    ];
  if (geste === 'trie') return [[geste, 'A1:B6']];
  if (geste === 'ouvre') return [[geste, String(entre(2))]];
  // La feuille B garde son nom, que les formules tirées citent.
  if (geste === 'renomme')
    return [
      ['ouvre', '0'],
      [geste, marque],
    ];
  return [[geste, place(geste === 'recopie' ? 3 : 1 + entre(2))]];
}

const [LISTE_L, LISTE_C] = ['C1:C6', 'A9:E9'];
/** Lignes et colonnes d'une plage, comptées à partir de 1. */
const placesDe = (plage: string) => {
  const [debut, fin = debut] = plage.split(':');
  const [colonne, ligne] = [(nom: string) => nom.charCodeAt(0) - 64, (nom: string) => Number(nom.slice(1))];
  return { l1: ligne(debut), c1: colonne(debut), l2: ligne(fin), c2: colonne(fin) };
};
const nommer = ({ l1, c1, l2, c2 }: ReturnType<typeof placesDe>) =>
  `${String.fromCharCode(64 + c1)}${l1}:${String.fromCharCode(64 + c2)}${l2}`;
/** Listes de choix et cases fusionnées de la feuille ouverte, par plage. */
const plages = (poste: Poste) =>
  poste.frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    const nom = ({ r1, c1, r2, c2 }: any): string =>
      [`${String.fromCharCode(65 + c1)}${r1 + 1}`, `${String.fromCharCode(65 + c2)}${r2 + 1}`].join(':');
    const listes = (ws.dataValidations?.elems ?? []).flatMap(({ ranges }: any): string[] => ranges.map(nom));
    const fusions = ws.mergeManager.getAll().map(({ bbox }: any) => nom(bbox));
    return { listes: listes.sort() as string[], fusions: fusions.sort() as string[] };
  });
const listes = async (poste: Poste) => (await plages(poste)).listes;

test.describe('ANN-34 : listes de choix et lignes retirées depuis une case', () => {
  test.describe.configure({ timeout: 120_000 });
  const cas = [
    ...['A1', 'A3', 'A6', 'A1:A6'].map((plage) => ({ geste: 'retire la ligne' as const, plage, liste: LISTE_L })),
    ...['A2', 'C2', 'E2', 'A2:E2'].map((plage) => ({ geste: 'retire la colonne' as const, plage, liste: LISTE_C })),
  ];
  for (const { geste, plage, liste } of cas)
    for (const ailleurs of [false, true])
      test(`${geste} ${plage}, ${ailleurs ? 'puis une autre ajoutée ailleurs' : 'rien ailleurs'}`, async ({
        browser,
        baseURL,
      }, testInfo) => {
        const postes = [await Poste.ouvrir(browser, baseURL), await Poste.ouvrir(browser, baseURL)];
        const classeur = await Classeur.lier(postes);
        const { l1, c1, l2, c2 } = placesDe(liste);
        const validations = [{ l1: `al${l1}`, c1: `ac${c1}`, l2: `al${l2}`, c2: `ac${c2}`, valeurs: ['Oui', 'Non'] }];
        expect(await classeur.recevoir([{ op: 'feuille.modifier', feuille: 'a', validations }])).toEqual([]);
        expect(await listes(postes[0])).toEqual([liste]);
        expect(await classeur.jouer(0, geste, plage)).toEqual([]);
        const retiree = placesDe(plage);
        const [debut, fin] = geste === 'retire la ligne' ? (['l1', 'l2'] as const) : (['c1', 'c2'] as const);
        const reste = placesDe(liste);
        reste[fin] -= retiree[fin] - retiree[debut] + 1;
        const attendue = reste[fin] < reste[debut] ? [] : [nommer(reste)];
        expect(await listes(postes[0])).toEqual(attendue);
        expect(await listes(postes[1])).toEqual(attendue);
        const autre: PasDunPoste =
          geste === 'retire la ligne' ? ['ajoute une ligne', 'A9'] : ['ajoute une colonne', 'H1'];
        if (ailleurs) expect(await classeur.jouer(1, ...autre)).toEqual([]);
        for (let fois = 0; fois < 2; fois += 1) {
          expect(await classeur.jouer(0, 'annule')).toEqual([]);
          expect(await listes(postes[0]), 'défait').toEqual([liste]);
          expect(await classeur.jouer(0, 'rétablit')).toEqual([]);
          expect(await listes(postes[0]), 'refait').toEqual(attendue);
        }
        for (const poste of postes) await poste.fermer(testInfo);
      });
});

test.describe('ANN-36 : cases fusionnées et ligne ou colonne ajoutée ailleurs au milieu', () => {
  test.describe.configure({ timeout: 120_000 });
  const cas: { titre: string; autre: PasDunPoste; attendue: string }[] = [
    { titre: 'une ligne au milieu', autre: ['ajoute une ligne', 'A4'], attendue: 'E3:G6' },
    { titre: 'une colonne au milieu', autre: ['ajoute une colonne', 'F1'], attendue: 'E3:H5' },
    { titre: 'une ligne au-dessus', autre: ['ajoute une ligne', 'A1'], attendue: 'E4:G6' },
  ];
  for (const { titre, autre, attendue } of cas)
    test(titre, async ({ browser, baseURL }, testInfo) => {
      const postes = [await Poste.ouvrir(browser, baseURL), await Poste.ouvrir(browser, baseURL)];
      const classeur = await Classeur.lier(postes);
      const vues = async () => (await Promise.all(postes.map(plages))).map(({ fusions }) => fusions);
      expect(await classeur.jouer(0, 'fusionne', 'E3:G5')).toEqual([]);
      expect(await classeur.jouer(1, ...autre)).toEqual([]);
      expect(await vues(), 'reçue').toEqual([[attendue], [attendue]]);
      expect(await classeur.jouer(0, 'annule')).toEqual([]);
      expect(await vues(), 'défaite').toEqual([[], []]);
      expect(await classeur.jouer(0, 'rétablit')).toEqual([]);
      expect(await vues(), 'refaite').toEqual([[attendue], [attendue]]);
      expect(await classeur.rouvrir(1), 'rouvert').toEqual([]);
      for (const poste of postes) await poste.fermer(testInfo);
    });
});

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
      for (const poste of postes) poste.permettreLesCirculaires();
      for (let graine = de; graine <= a; graine += 1) {
        const alea = prng(graine);
        const classeur = await Classeur.lier(postes);
        const avant = await postes[0].photo();
        const joues: string[] = [];
        for (let rang = 0; rang < GESTES_PAR_PARTIE; rang += 1) {
          const poste = nombre === 2 && alea() > 0.6 ? 1 : 0;
          const tires = tirer(alea, `P${poste + 1}-${rang}`);
          // Les gestes de l'autre arrivent souvent à plusieurs, et une partie sur deux les fait d'un trait.
          const dunTrait = graine % 2 === 0;
          if (poste || dunTrait)
            for (let n = 0; alea() > 0.5; n += 1) tires.push(...tirer(alea, `P${poste + 1}-${rang}-${n}`));
          joues.push(`${poste + 1} ${tires.map((geste) => geste.join(' ')).join(dunTrait ? ' puis ' : ' + ')}`);
          const repere = `graine ${graine}\n${joues.join('\n')}`;
          const vus = dunTrait ? classeur.jouerDunTrait(poste, tires) : classeur.jouerEnsemble(poste, tires);
          expect(await vus, repere).toEqual([]);
        }
        if (nombre === 2) {
          expect(await classeur.rouvrir(1), `graine ${graine}, rouvert\n${joues.join('\n')}`).toEqual([]);
          continue;
        }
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
