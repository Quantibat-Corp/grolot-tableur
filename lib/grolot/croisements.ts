// Lignes et colonnes changées de deux côtés à la fois : un geste d'ici, et ce que Grolot a écrit sans lui. Chacun vaut pour
// l'état où il a été fait ; joué après l'autre, il change de place.

import type { Structure } from './ombre';
import { deplacer } from './references';

/**
 * Lignes ou colonnes ajoutées ou retirées. `ordre` : leurs rangs parmi toutes celles qu'a eues la feuille, retirées
 * comprises, quand on les connaît.
 */
export type Remaniement = Structure & { ordre?: readonly number[] };

type Croises = { geste: Remaniement | null; autres: Remaniement[] };

const ajout = (modele: Remaniement, position: number, nombre: number, ordre = modele.ordre): Remaniement =>
  ({ type: `${axe(modele)}+`, ws: modele.ws, position, nombre, ...(ordre ? { ordre } : {}) }) as Remaniement;

const retrait = (modele: Remaniement, [debut, fin]: [number, number]): Remaniement =>
  ({
    type: `${axe(modele)}-`,
    ws: modele.ws,
    debut,
    fin,
    ...(modele.ordre ? { ordre: modele.ordre } : {}),
  }) as Remaniement;

const axe = ({ type }: Structure) => (type.startsWith('lignes') ? 'lignes' : 'colonnes');

/** Ce qui défait ce changement. */
export const inverse = (geste: Remaniement): Remaniement =>
  'position' in geste
    ? retrait(geste, [geste.position, geste.position + geste.nombre - 1])
    : ajout(geste, geste.debut, geste.fin - geste.debut + 1);

/**
 * Combien des lignes ajoutées par `autre`, à la même place que celles de `geste`, vont au-dessus : celles qui y étaient avant
 * d'être retirées. Null quand il y en a entre celles de `geste`.
 */
function auDessus({ ordre: autres }: Remaniement, { ordre: siennes }: Remaniement): number | null {
  if (!autres || !siennes?.length) return 0;
  const [premiere, derniere] = [siennes[0], siennes[siennes.length - 1]];
  if (autres.some((rang) => premiere < rang && rang < derniere)) return null;
  return autres.filter((rang) => rang < premiere).length;
}

/**
 * `geste` et `autre` partent du même état : rend le premier tel qu'il se joue après le second, null s'il n'y reste rien à
 * faire, et le second tel qu'il se joue après le premier. Null quand `geste` en serait coupé en deux.
 */
function croiser(geste: Remaniement, autre: Remaniement): Croises | null {
  if (geste.ws !== autre.ws || axe(geste) !== axe(autre)) return { geste, autres: [autre] };
  if ('position' in geste) {
    const { position, nombre } = geste;
    if ('position' in autre) {
      if (autre.position < position) return { geste: ajout(geste, position + autre.nombre, nombre), autres: [autre] };
      if (autre.position > position) return { geste, autres: [ajout(autre, autre.position + nombre, autre.nombre)] };
      const dessus = auDessus(autre, geste);
      if (dessus === null) return null;
      const { nombre: siennes, ordre } = autre;
      return {
        geste: ajout(geste, position + dessus, nombre),
        autres: [
          ...(dessus ? [ajout(autre, position, dessus, ordre?.slice(0, dessus))] : []),
          ...(dessus < siennes
            ? [ajout(autre, position + dessus + nombre, siennes - dessus, ordre?.slice(dessus))]
            : []),
        ],
      };
    }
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
  const ordre = geste.ordre?.filter((_, rang) => debut + rang < autre.debut || autre.fin < debut + rang);
  return {
    geste: reste && retrait({ ...geste, ordre }, reste),
    autres: siennes ? [retrait(autre, siennes)] : [],
  };
}

/** De même pour une suite de changements, chacun après le précédent. */
function traverser(geste: Remaniement, autres: readonly Remaniement[]): Croises | null {
  let reste: Remaniement | null = geste;
  const suite: Remaniement[] = [];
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
  remaniements: Remaniement[],
  present: number,
  structures: Remaniement[],
): { etats: Remaniement[][]; remaniements: (Remaniement | null)[] } | null {
  const etats: Remaniement[][] = [];
  const suites: (Remaniement | null)[] = [];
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
