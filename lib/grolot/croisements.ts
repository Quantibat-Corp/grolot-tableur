// Lignes et colonnes changées de deux côtés à la fois : un geste d'ici, et ce que Grolot a écrit sans lui. Chacun vaut pour
// l'état où il a été fait ; joué après l'autre, il change de place.

import type { Structure } from './ombre';
import { deplacer } from './references';

type Croises = { geste: Structure | null; autres: Structure[] };

const ajout = (modele: Structure, position: number, nombre: number): Structure =>
  ({ type: `${axe(modele)}+`, ws: modele.ws, position, nombre }) as Structure;

const retrait = (modele: Structure, [debut, fin]: [number, number]): Structure =>
  ({ type: `${axe(modele)}-`, ws: modele.ws, debut, fin }) as Structure;

const axe = ({ type }: Structure) => (type.startsWith('lignes') ? 'lignes' : 'colonnes');

/** Ce qui défait ce changement. */
export const inverse = (geste: Structure): Structure =>
  'position' in geste
    ? retrait(geste, [geste.position, geste.position + geste.nombre - 1])
    : ajout(geste, geste.debut, geste.fin - geste.debut + 1);

/**
 * `geste` et `autre` partent du même état : rend le premier tel qu'il se joue après le second, null s'il n'y reste rien à
 * faire, et le second tel qu'il se joue après le premier. Null quand l'un ajoute au milieu de ce que l'autre retire.
 */
function croiser(geste: Structure, autre: Structure): Croises | null {
  if (geste.ws !== autre.ws || axe(geste) !== axe(autre)) return { geste, autres: [autre] };
  if ('position' in geste) {
    const { position, nombre } = geste;
    if ('position' in autre)
      return autre.position < position
        ? { geste: ajout(geste, position + autre.nombre, nombre), autres: [autre] }
        : { geste, autres: [ajout(autre, autre.position + nombre, autre.nombre)] };
    const { debut, fin } = autre;
    const dessous = [Math.max(debut, position) + nombre, fin + nombre] as [number, number];
    if (debut >= position) return { geste, autres: [retrait(autre, dessous)] };
    const apres = ajout(geste, Math.max(debut, position - (fin - debut + 1)), nombre);
    if (fin < position) return { geste: apres, autres: [autre] };
    // De part et d'autre des lignes ajoutées ici : celles du dessous d'abord, les autres gardent leur rang.
    return { geste: apres, autres: [retrait(autre, dessous), retrait(autre, [debut, position - 1])] };
  }
  const { debut, fin } = geste;
  if ('position' in autre && debut < autre.position && autre.position <= fin) return null;
  const reste = deplacer([debut, fin], autre);
  if ('position' in autre) {
    const position = autre.position > fin ? autre.position - (fin - debut + 1) : autre.position;
    return { geste: retrait(geste, reste!), autres: [ajout(autre, position, autre.nombre)] };
  }
  const siennes = deplacer([autre.debut, autre.fin], geste);
  return { geste: reste && retrait(geste, reste), autres: siennes ? [retrait(autre, siennes)] : [] };
}

/** De même pour une suite de changements, chacun après le précédent. */
function traverser(geste: Structure, autres: readonly Structure[]): Croises | null {
  let reste: Structure | null = geste;
  const suite: Structure[] = [];
  for (const autre of autres) {
    const croises: Croises | null = reste ? croiser(reste, autre) : { geste: null, autres: [autre] };
    if (!croises) return null;
    suite.push(...croises.autres);
    reste = croises.geste;
  }
  return { geste: reste, autres: suite };
}

/**
 * Remaniements d'une pile d'annulation, les `present` premiers faits et les autres défaits, quand Grolot en joue d'autres
 * (`structures`) : ce que ceux-ci deviennent avant le premier, entre chacun et après le dernier (`etats`), et ce que chaque
 * remaniement devient, null s'il n'en reste rien. Null si l'un d'eux ne se rejoue plus.
 */
export function croiserLaPile(
  remaniements: Structure[],
  present: number,
  structures: Structure[],
): { etats: Structure[][]; remaniements: (Structure | null)[] } | null {
  const etats: Structure[][] = [];
  const suites: (Structure | null)[] = [];
  etats[present] = structures;
  for (let etat = present - 1; etat >= 0; etat -= 1) {
    const croises = traverser(inverse(remaniements[etat]), etats[etat + 1]);
    if (!croises) return null;
    suites[etat] = croises.geste && inverse(croises.geste);
    etats[etat] = croises.autres;
  }
  for (let etat = present; etat < remaniements.length; etat += 1) {
    const croises = traverser(remaniements[etat], etats[etat]);
    if (!croises) return null;
    suites[etat] = croises.geste;
    etats[etat + 1] = croises.autres;
  }
  return { etats, remaniements: suites };
}
