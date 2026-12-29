import { beforeEach, describe, expect, it } from 'vitest';
import type { Structure } from '../../lib/grolot/ombre';
import { Retraits } from '../../lib/grolot/retraits';

const retrait = (debut: number, fin: number, ws = '1', axe = 'lignes'): Structure =>
  ({ type: `${axe}-`, ws, debut, fin }) as Structure;
const ajout = (position: number, nombre: number, ws = '1', axe = 'lignes'): Structure =>
  ({ type: `${axe}+`, ws, position, nombre }) as Structure;

describe('lignes et colonnes rendues par Ctrl+Z', () => {
  /** Lignes d'un geste, telles que l'éditeur les garde. */
  const item = (from: number, to: number) => ({ SheetId: '1', Data: { bRow: true, from, to } });
  let un: { Items: ReturnType<typeof item>[] };
  let deux: typeof un;
  let points: (typeof un)[];
  beforeEach(() => {
    un = { Items: [item(4, 5), item(4, 4)] };
    deux = { Items: [item(1, 1)] };
    points = [un, deux];
  });

  it('relie les nouveaux identifiants aux anciens, d’un aller-retour à l’autre', () => {
    const retraits = new Retraits();
    expect(retraits.suivre(retrait(4, 5), ['a', 'b'], [un], points)).toBeNull();
    expect(retraits.suivre(ajout(4, 2), ['c', 'd'], [un], points)).toEqual(['a', 'b']);
    // Rendues une fois : le même geste ne les rend pas deux fois.
    expect(retraits.suivre(ajout(4, 2), ['e', 'f'], [un], points)).toBeNull();
    retraits.suivre(retrait(4, 5), ['c', 'd'], [un], points);
    expect(retraits.suivre(ajout(4, 2), ['g', 'h'], [un], points)).toEqual(['c', 'd']);
  });

  it('laisse neuve une ligne que rien ne rend', () => {
    const retraits = new Retraits();
    retraits.suivre(retrait(4, 4), ['a'], [un], points);
    for (const [evenement, gestes] of [
      [ajout(4, 1), [deux]], // un autre geste, à la même place
      [ajout(5, 1), [un]],
      [ajout(4, 2), [un]],
      [ajout(4, 1, '2'), [un]],
      [ajout(4, 1, '1', 'colonnes'), [un]],
    ] as [Structure, object[]][]) {
      expect(retraits.suivre(evenement, ['b', 'c'], gestes, points)).toBeNull();
    }
    expect(retraits.suivre(ajout(4, 1), ['b'], [un], points)).toEqual(['a']);
  });

  it('suit un retrait que Grolot a fait changer de place', () => {
    const retraits = new Retraits();
    retraits.suivre(retrait(4, 4), ['a'], [un], points);
    Object.assign(un.Items[1].Data, { from: 7, to: 7 });
    expect(retraits.suivre(ajout(4, 1), ['b'], [un], points)).toBeNull();
    expect(retraits.suivre(ajout(7, 1), ['b'], [un], points)).toEqual(['a']);
  });

  it('distingue deux retraits du même geste au même rang', () => {
    const retraits = new Retraits();
    un.Items = [item(4, 4), item(4, 4)];
    retraits.suivre(retrait(4, 4), ['a'], [un], points);
    retraits.suivre(retrait(4, 4), ['b'], [un], points);
    expect(retraits.suivre(ajout(4, 1), ['c'], [un], points)).toEqual(['b']);
    expect(retraits.suivre(ajout(4, 1), ['d'], [un], points)).toEqual(['a']);
  });

  it('dit les lignes rendues que « Rétablir » retirerait encore', () => {
    const retraits = new Retraits();
    retraits.suivre(retrait(4, 5), ['a', 'b'], [un], points);
    expect(retraits.rendues(points)).toEqual(new Set());
    retraits.suivre(ajout(4, 2), ['c', 'd'], [un], points);
    expect(retraits.rendues(points)).toEqual(new Set(['c', 'd']));
    // Un geste neuf efface ceux à refaire.
    expect(retraits.rendues([deux])).toEqual(new Set());
    retraits.suivre(retrait(4, 5), ['c', 'd'], [un], points);
    expect(retraits.rendues(points)).toEqual(new Set());
  });

  it('oublie un geste que l’éditeur ne peut plus défaire', () => {
    const retraits = new Retraits();
    retraits.suivre(retrait(4, 4), ['a'], [un], points);
    retraits.suivre(retrait(1, 1), ['z'], [deux], [deux]);
    expect(retraits.suivre(ajout(4, 1), ['b'], [un], points)).toBeNull();
  });
});
