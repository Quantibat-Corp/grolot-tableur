/**
 * La sélection suit ses lignes et ses colonnes quand Grolot en insère ou en retire avant elles, comme dans Google
 * Sheets : la frappe suivante part dans la case choisie, pas dans celle qui a pris sa place. La vue ne défile pas.
 */

/**
 * Lignes ou colonnes insérées (`nombre` positif, sous ces `ids`) ou retirées (négatif) dans une feuille, à partir de cette
 * position. `enBout` : elles ont pris les places vides d'après la dernière, sans rien déplacer.
 */
export type Deplacement = {
  wsId: string;
  axe: 'lignes' | 'colonnes';
  position: number;
  nombre: number;
  ids?: readonly string[];
  enBout?: boolean;
};

type Bornes = { debut: number; fin: number };

/** Plage après un déplacement ; retirée en entier, il en reste la case qui a pris sa place. */
export function bornesSuivies({ debut, fin }: Bornes, { position, nombre }: Deplacement, max: number): Bornes {
  if (debut === 0 && fin >= max) return { debut, fin };
  const suivi = (rang: number) => (rang >= position ? Math.min(rang + nombre, max) : rang);
  if (nombre > 0) return { debut: suivi(debut), fin: suivi(fin) };
  const retireesAvant = (rang: number) => Math.min(Math.max(rang - position, 0), -nombre);
  const premier = debut - retireesAvant(debut);
  return { debut: premier, fin: Math.max(premier, fin - retireesAvant(fin + 1)) };
}

/** Des lignes ou des colonnes de la plage sont-elles retirées ? */
const entamee = ({ debut, fin }: Bornes, { position, nombre }: Deplacement) =>
  nombre < 0 && position <= fin && debut < position - nombre;

/** Rend vrai si une partie de la sélection a été retirée : elle ne désigne plus ce que l'utilisateur avait choisi. */
export function suivreLaSelection(win: any, deplacements: Deplacement[]): boolean {
  const ws = win.Asc.editor.wbModel?.getActiveWs?.();
  const siens = ws ? deplacements.filter(({ wsId }) => wsId === String(ws.getId())) : [];
  const selection = ws?.selectionRange;
  if (!siens.length || !selection) return false;
  let retiree = false;
  const vue = win.Asc.editor.wb.getWorksheet();
  const { gc_nMaxRow0: maxLigne, gc_nMaxCol0: maxColonne } = win.AscCommon;
  vue.cleanSelection();
  const active = selection.activeCell;
  for (const deplacement of siens) {
    const lignes = deplacement.axe === 'lignes';
    const [debut, fin, max] = lignes ? ['r1', 'r2', maxLigne] : ['c1', 'c2', maxColonne];
    for (const plage of selection.ranges) {
      const bornes = { debut: plage[debut], fin: plage[fin] };
      const suivies = bornesSuivies(bornes, deplacement, max);
      retiree ||= entamee(bornes, deplacement);
      plage[debut] = suivies.debut;
      plage[fin] = suivies.fin;
    }
    const rang = lignes ? 'row' : 'col';
    active[rang] = bornesSuivies({ debut: active[rang], fin: active[rang] }, deplacement, max).debut;
  }
  // Ligne active retirée au bas de sa plage : la case active reste dans la plage.
  const sienne = selection.ranges[selection.activeCellId] ?? selection.ranges[0];
  active.row = Math.min(Math.max(active.row, sienne.r1), sienne.r2);
  active.col = Math.min(Math.max(active.col, sienne.c1), sienne.c2);
  vue._drawSelection();
  return retiree;
}
