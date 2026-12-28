// Lignes et colonnes ajoutées ou retirées à travers une formule sur plusieurs cases.
//
// - Le moteur refuse ce geste à l'utilisateur, quelle que soit la formule : une seule `=A2:A200*B2:B200` empêchait d'ajouter
//   une ligne au tableau. Comme dans Excel, il ne reste refusé que pour une étendue fixe (Ctrl+Maj+Entrée).
// - Écrit par Grolot, il laissait à la formule son ancienne étendue, sur les cases voisines. Une étendue fixe suit ses cases
//   restantes ; une formule qui suit la taille de son résultat se repose à sa place, et part avec sa première case.

import type { Axe, Plage } from './disposition';
import { matriciellesDe, poserMatricielle } from './matrices';
import { entieres } from './mouvements';

const MARQUE = Symbol.for('grolot.etendues-traversees');
const GESTES: [nom: string, axe: Axe, ajout: boolean][] = [
  ['_insertRowsBefore', 'lignes', true],
  ['_insertColsBefore', 'colonnes', true],
  ['_removeRows', 'lignes', false],
  ['_removeCols', 'colonnes', false],
];
const estDynamique = (formule: any): boolean => (formule.getCm?.() ?? null) !== null;
const bornes = (axe: Axe) => (axe === 'lignes' ? (['r1', 'r2'] as const) : (['c1', 'c2'] as const));

/** Corrige les lignes et colonnes du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerEtenduesTraversees(win: any): boolean {
  const feuilles = win?.Asc?.editor?.wbModel?.aWorksheets?.[0]?.constructor?.prototype;
  if (!feuilles?.checkShiftArrayFormulas || GESTES.some(([nom]) => !feuilles[nom])) return false;
  if (feuilles[MARQUE]) return true;
  feuilles[MARQUE] = true;

  const permettre = feuilles.checkShiftArrayFormulas;
  feuilles.checkShiftArrayFormulas = function (this: any, plage: Plage, decalage: { row: number; col: number }) {
    if (permettre.call(this, plage, decalage)) return true;
    const axe: Axe = decalage.row ? 'lignes' : 'colonnes';
    const [debut, fin] = bornes(axe);
    const { r1, r2, c1, c2 } = entieres(win, axe, plage[debut], plage[fin] - plage[debut] + 1);
    if (plage.r1 !== r1 || plage.r2 !== r2 || plage.c1 !== c1 || plage.c2 !== c2) return false;
    const passees = traversees(this, axe, plage, decalage.row + decalage.col > 0);
    return passees.every(({ formule }) => estDynamique(formule));
  };

  for (const [nom, axe, ajout] of GESTES) {
    const jouer = feuilles[nom];
    feuilles[nom] = function (this: any, position: number, nombreOuFin: number) {
      const { bUndoChanges, bRedoChanges } = this.workbook;
      const plage = entieres(win, axe, position, ajout ? nombreOuFin : nombreOuFin - position + 1);
      const rejoue = Boolean(bUndoChanges || bRedoChanges);
      const passees = traversees(this, axe, plage, ajout);
      if (!passees.length) return jouer.call(this, position, nombreOuFin);
      const passer = () => {
        const suites = passees.map((passee) => laisserPasser(win, this, axe, plage, ajout, passee));
        const fait = jouer.call(this, position, nombreOuFin);
        for (const suite of suites) suite();
        return fait;
      };
      if (rejoue) return passer();
      const { History } = win.AscCommon;
      History.Create_NewPoint();
      History.StartTransaction();
      try {
        return passer();
      } finally {
        History.EndTransaction();
      }
    };
  }
  return true;
}

type Traversee = { formule: any; ref: Plage };

/** Formules qui perdent une partie de leurs cases, ou en gagnent entre elles. */
function traversees(ws: any, axe: Axe, plage: Plage, ajout: boolean): Traversee[] {
  const [debut, fin] = bornes(axe);
  const [premier, dernier] = [plage[debut], plage[fin]];
  return matriciellesDe(ws, ajout ? { ...plage, [fin]: premier } : plage).filter(({ ref }) =>
    ajout ? ref[debut] < premier : ref[debut] < premier || ref[fin] > dernier,
  );
}

/**
 * Retire la formule du passage, et rend sa suite, à jouer une fois les lignes ou les colonnes changées : d'ici là, elle
 * attend sur une seule case, où le moteur décale ce qu'elle lit.
 */
function laisserPasser(
  win: any,
  ws: any,
  axe: Axe,
  plage: Plage,
  ajout: boolean,
  { formule, ref }: Traversee,
): () => void {
  const [debut, fin] = bornes(axe);
  const [premier, dernier] = [plage[debut], plage[fin]];
  const teteRetiree = !ajout && ref[debut] >= premier;
  const suit = estDynamique(formule) ? 'd' : '';
  const texte = `=${ws.getRange3(ref.r1, ref.c1, ref.r1, ref.c1).getFormula()}`;
  ws.getRange3(ref.r1, ref.c1, ref.r2, ref.c2).cleanText();
  if (suit && teteRetiree) return () => {};
  const seule = { ...ref, [debut]: teteRetiree ? dernier + 1 : ref[debut] };
  const retirees = Math.min(ref[fin], dernier) - Math.max(ref[debut], premier) + 1;
  const taille = ref[fin] - ref[debut] + 1 + (ajout ? dernier - premier + 1 : -retirees);
  poserMatricielle(win, ws, seule.r1, seule.c1, texte, '1x1');
  return () => {
    const [r1, c1] = axe === 'lignes' ? [Math.min(seule.r1, premier), ref.c1] : [ref.r1, Math.min(seule.c1, premier)];
    const [lignes, colonnes] = axe === 'lignes' ? [taille, ref.c2 - ref.c1 + 1] : [ref.r2 - ref.r1 + 1, taille];
    const suivie = `=${ws.getRange3(r1, c1, r1, c1).getFormula()}`;
    poserMatricielle(win, ws, r1, c1, suivie, `${lignes}x${colonnes}${suit}`);
  };
}
