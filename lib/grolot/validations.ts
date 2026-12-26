// Listes de validation d'une feuille gardées par Grolot (Statut du Métré, À prévoir du Chiffrage) : liste de choix
// avec la flèche de la cellule, sans message d'erreur bloquant (Grolot refuse lui-même une valeur et la remet).
// Lecture dans le modèle de l'éditeur et pose par ses accesseurs, qui tiennent l'historique. Les autres types de
// validation (nombre, date, formule) ne sont ni lus ni touchés.

import type { Plage } from './disposition';

/** Liste de validation à des positions de l'éditeur : une plage, les valeurs dans l'ordre. */
export type ValidationLue = Plage & { valeurs: string[] };

/** Au-delà, une liste en ligne ne tient plus dans le fichier Excel (255 caractères). */
const LONGUEUR_MAX_EN_LIGNE = 255;

const cleValeurs = (valeurs: string[]) => JSON.stringify(valeurs);

/**
 * Forme canonique : pour chaque liste de valeurs, les cellules couvertes découpées toujours de la même façon
 * (bandes de lignes, colonnes contiguës fusionnées, bandes identiques réunies), triées. Deux écritures du même
 * sens (une plage ou deux plages jointives, dans un autre ordre) donnent la même forme.
 */
export function canoniques(validations: ValidationLue[]): ValidationLue[] {
  const groupes = new Map<string, { valeurs: string[]; plages: Plage[] }>();
  for (const v of validations) {
    if (v.r1 > v.r2 || v.c1 > v.c2) continue;
    const cle = cleValeurs(v.valeurs);
    const groupe = groupes.get(cle) ?? { valeurs: [...v.valeurs], plages: [] };
    groupe.plages.push({ r1: v.r1, c1: v.c1, r2: v.r2, c2: v.c2 });
    groupes.set(cle, groupe);
  }
  const resultat: ValidationLue[] = [];
  for (const { valeurs, plages } of groupes.values())
    for (const p of decouper(plages)) resultat.push({ ...p, valeurs });
  return resultat.sort(
    (a, b) =>
      a.r1 - b.r1 ||
      a.c1 - b.c1 ||
      a.r2 - b.r2 ||
      a.c2 - b.c2 ||
      cleValeurs(a.valeurs).localeCompare(cleValeurs(b.valeurs)),
  );
}

/** Réunion de rectangles en rectangles disjoints, découpage unique pour un même ensemble de cellules. */
function decouper(plages: Plage[]): Plage[] {
  const bornes = [...new Set(plages.flatMap((p) => [p.r1, p.r2 + 1]))].sort((a, b) => a - b);
  const bandes: { r1: number; r2: number; colonnes: [number, number][] }[] = [];
  for (let i = 0; i < bornes.length - 1; i++) {
    const [r1, r2] = [bornes[i], bornes[i + 1] - 1];
    const intervalles = plages
      .filter((p) => p.r1 <= r1 && p.r2 >= r2)
      .map((p): [number, number] => [p.c1, p.c2])
      .sort((a, b) => a[0] - b[0]);
    const colonnes: [number, number][] = [];
    for (const [c1, c2] of intervalles) {
      const dernier = colonnes[colonnes.length - 1];
      if (dernier && c1 <= dernier[1] + 1) dernier[1] = Math.max(dernier[1], c2);
      else colonnes.push([c1, c2]);
    }
    if (!colonnes.length) continue;
    const precedente = bandes[bandes.length - 1];
    if (precedente && precedente.r2 + 1 === r1 && JSON.stringify(precedente.colonnes) === JSON.stringify(colonnes))
      precedente.r2 = r2;
    else bandes.push({ r1, r2, colonnes });
  }
  return bandes.flatMap((b) => b.colonnes.map(([c1, c2]) => ({ r1: b.r1, c1, r2: b.r2, c2 })));
}

export function memesValidationsLues(a: ValidationLue[], b: ValidationLue[]): boolean {
  return JSON.stringify(canoniques(a)) === JSON.stringify(canoniques(b));
}

/**
 * Plages bornées à l'étendue de la feuille : une liste posée jusqu'au bout de la feuille (colonne ou ligne
 * entière) s'arrête à la dernière ligne ou colonne de la feuille ; une liste entièrement au-delà disparaît.
 */
export function bornerValidations(
  validations: ValidationLue[],
  lignes: number,
  colonnes: number,
  max: { lignes: number; colonnes: number },
): ValidationLue[] {
  return validations
    .map((v) => ({
      ...v,
      r2: v.r2 >= max.lignes - 1 ? Math.min(v.r2, lignes - 1) : v.r2,
      c2: v.c2 >= max.colonnes - 1 ? Math.min(v.c2, colonnes - 1) : v.c2,
    }))
    .filter((v) => v.r1 <= v.r2 && v.c1 <= v.c2);
}

/** Une liste posée jusqu'au bout de la feuille n'étend pas la feuille. */
export function etendueValidations(
  validations: ValidationLue[],
  max: { lignes: number; colonnes: number },
): { ligne: number; colonne: number } {
  let ligne = -1;
  let colonne = -1;
  for (const v of validations) {
    if (v.r2 < max.lignes - 1) ligne = Math.max(ligne, v.r2);
    if (v.c2 < max.colonnes - 1) colonne = Math.max(colonne, v.c2);
  }
  return { ligne, colonne };
}

const litteral = (valeur: string) => `"${valeur.replace(/"/g, '""')}"`;

/**
 * Source de la liste, écrite sans dépendre de la langue de l'éditeur : une liste en ligne (« "a,b,c" »), comme
 * Excel ; un tableau de constantes (« {"a, b","c"} ») quand une valeur contient une virgule, que la liste en ligne
 * couperait, ou quand la liste dépasse ce qu'Excel accepte en ligne.
 */
export function sourceListe(valeurs: string[]): string {
  const enLigne = valeurs.join(',');
  if (!valeurs.some((v) => v.includes(',')) && enLigne.length <= LONGUEUR_MAX_EN_LIGNE) return litteral(enLigne);
  return `{${valeurs.map(litteral).join(',')}}`;
}

/** Les limites de la grille de l'éditeur. */
export function limites(win: any): { lignes: number; colonnes: number } {
  return { lignes: win?.AscCommon?.gc_nMaxRow ?? 1048576, colonnes: win?.AscCommon?.gc_nMaxCol ?? 16384 };
}

/** Type « liste » de l'éditeur (Asc.EDataValidationType.List). */
const LISTE = 4;
const estListe = (win: any, dv: any) => dv?.type === (win?.Asc?.EDataValidationType?.List ?? LISTE);

/** Valeurs proposées par une validation, telles que l'éditeur les montre dans la flèche de la cellule. */
function valeursDe(ws: any, dv: any): string[] | null {
  try {
    const lues = dv._getListValues?.(ws)?.[0];
    return Array.isArray(lues) ? lues.map((v: unknown) => String(v)) : null;
  } catch {
    return null;
  }
}

/** Listes de validation de la feuille, une entrée par plage, aux positions de l'éditeur (non bornées). */
export function lireValidations(win: any, ws: any): ValidationLue[] {
  const resultat: ValidationLue[] = [];
  for (const dv of ws?.dataValidations?.elems ?? []) {
    if (!estListe(win, dv)) continue;
    const valeurs = valeursDe(ws, dv);
    if (!valeurs) continue;
    for (const p of dv.ranges ?? []) resultat.push({ r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2, valeurs });
  }
  return resultat;
}

/** Listes de validation telles qu'elles sont posées : plages et source. Une source calculée change seule de valeurs. */
export function sourcesValidations(win: any, ws: any): string[] {
  return (ws?.dataValidations?.elems ?? [])
    .filter((dv: any) => estListe(win, dv))
    .map((dv: any) => {
      const plages = (dv.ranges ?? []).map((p: any) => `${p.r1}:${p.c1}:${p.r2}:${p.c2}`).sort();
      return `${plages.join(' ')} ${dv.formula1?.text ?? ''}`;
    })
    .sort();
}

/**
 * Listes de validation de la feuille amenées à `voulues` : sans effet si elles ont déjà ce sens ; sinon les
 * listes présentes sont retirées et les voulues posées, une validation par liste de valeurs.
 */
export function poserValidations(win: any, ws: any, voulues: ValidationLue[]): void {
  const max = limites(win);
  const cible = canoniques(voulues.filter((v) => v.r2 < max.lignes && v.c2 < max.colonnes));
  if (memesValidationsLues(lireValidations(win, ws), cible)) return;
  if (!ws.dataValidations && !cible.length) return;
  // Copie de la liste : chaque retrait la modifie.
  for (const dv of (ws.dataValidations?.elems ?? []).slice())
    if (estListe(win, dv)) ws.dataValidations.delete(ws, dv.Id, true);
  const groupes = new Map<string, ValidationLue[]>();
  for (const v of cible) groupes.set(cleValeurs(v.valeurs), [...(groupes.get(cleValeurs(v.valeurs)) ?? []), v]);
  for (const plages of groupes.values()) {
    const dv = new win.AscCommonExcel.CDataValidation();
    dv.type = win.Asc.EDataValidationType.List;
    dv.allowBlank = true;
    dv.showDropDown = false; // au sens d'Excel : la flèche est montrée
    dv.showErrorMessage = false;
    dv.showInputMessage = false;
    dv.ranges = plages.map((p) => new win.Asc.Range(p.c1, p.r1, p.c2, p.r2));
    dv.formula1 = new win.Asc.CDataFormula(sourceListe(plages[0].valeurs));
    ws.addDataValidation(dv, true);
  }
}
