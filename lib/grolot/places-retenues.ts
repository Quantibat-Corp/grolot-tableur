// Ce que l'éditeur retient par sa place une fois le geste fait, quand Grolot insère ou retire des lignes ou des colonnes :
// les cases coupées (Ctrl+X), que le collage déplacerait à la place des voisines, et les options proposées après un
// collage ou une saisie, qui annulent le dernier geste avant de le refaire autrement au même endroit.

import { bornesSuivies, type Deplacement } from './selection';

type Plage = { r1: number; c1: number; r2: number; c2: number };

/** Plage après ces déplacements ; null quand toutes ses lignes ou ses colonnes sont retirées. */
function suivie(win: any, plage: Plage, deplacements: Deplacement[]): Plage | null {
  const { gc_nMaxRow0: maxLigne, gc_nMaxCol0: maxColonne } = win.AscCommon;
  const place = { r1: plage.r1, c1: plage.c1, r2: plage.r2, c2: plage.c2 };
  for (const deplacement of deplacements) {
    const { axe, position, nombre } = deplacement;
    const [debut, fin, max] =
      axe === 'lignes' ? (['r1', 'r2', maxLigne] as const) : (['c1', 'c2', maxColonne] as const);
    if (nombre < 0 && position <= place[debut] && place[fin] < position - nombre) return null;
    const bornes = bornesSuivies({ debut: place[debut], fin: place[fin] }, deplacement, max);
    [place[debut], place[fin]] = [bornes.debut, bornes.fin];
  }
  return place;
}

/** Les cases coupées ou copiées gardent leur cadre ; coupées puis retirées ailleurs, il n'y a plus rien à déplacer. */
export function suivreLaCoupe(win: any, deplacements: Deplacement[]): void {
  const { wb } = win.Asc.editor;
  for (const vue of Object.values<any>(wb?.wsViews ?? {})) {
    const plages: Plage[] | null = vue?.getCutRange?.() ?? null;
    const siens = plages ? deplacements.filter(({ wsId }) => wsId === String(vue.model.getId())) : [];
    if (!plages || !siens.length) continue;
    const restantes = plages.map((plage) => suivie(win, plage, siens)).filter((plage) => plage !== null);
    if (!restantes.length) {
      if (String(wb.cutIdSheet) === String(vue.model.getId())) wb.cleanCutData(true, true);
      vue.setCutRange(null);
      continue;
    }
    // Des plages à elle : la sélection, dont elles viennent, suit de son côté.
    vue.setCutRange(restantes.map(({ r1, c1, r2, c2 }) => new win.Asc.Range(c1, r1, c2, r2)));
  }
}

/** Ferme « Options de collage » et les corrections automatiques : leur geste n'est plus le dernier, ni à la même place. */
export function oublierLesOptions(win: any): void {
  win.AscCommon.g_specialPasteHelper?.SpecialPasteButton_Hide?.(true);
  win.Asc.editor.wb?.toggleAutoCorrectOptions?.(false);
}
