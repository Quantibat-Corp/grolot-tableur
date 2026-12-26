import { describe, expect, it } from 'vitest';
import { feuilleVide, Ombre, type Structure } from '../../lib/grolot/ombre';
import { OrdreEcran } from '../../lib/grolot/ordre-ecran';

function ecran() {
  const ombre = new Ombre();
  const feuille = feuilleVide('metre', 'ws1', 'Métré');
  feuille.lignes = ['l1', 'l2', 'l3', 'l4'];
  feuille.colonnes = ['c1', 'c2', 'c3'];
  ombre.feuilles.push(feuille);
  const signales: Structure[] = [];
  return { ombre, feuille, signales, ordre: new OrdreEcran(ombre, signales) };
}
const plus = (position: number, nombre = 1): Structure => ({ type: 'lignes+', ws: 'ws1', position, nombre });
const moins = (debut: number, fin = debut): Structure => ({ type: 'lignes-', ws: 'ws1', debut, fin });

describe('ordre des lignes à l’écran pendant une écriture de Grolot', () => {
  it('suit une insertion et une suppression faites', () => {
    const { feuille, signales, ordre } = ecran();
    signales.push(plus(1, 2));
    expect(ordre.suivre(['n1', 'n2'])).toBe(true);
    signales.push({ type: 'colonnes-', ws: 'ws1', debut: 1, fin: 1 });
    expect(ordre.suivre()).toBe(true);
    expect(feuille.lignes).toEqual(['l1', 'n1', 'n2', 'l2', 'l3', 'l4']);
    expect(feuille.colonnes).toEqual(['c1', 'c3']);
    expect(ordre.defaire()).toBe(false);
  });

  it('ne bouge pas quand l’éditeur n’a rien déplacé', () => {
    const { feuille, ordre } = ecran();
    expect(ordre.suivre(['n1'])).toBe(false);
    expect(feuille.lignes).toEqual(['l1', 'l2', 'l3', 'l4']);
  });

  it('retrouve l’ordre de départ quand l’éditeur défait tout, une ligne remplacée comprise', () => {
    const { feuille, signales, ordre } = ecran();
    const faire = (mouvement: Structure, ids?: string[]) => {
      signales.push(mouvement);
      ordre.suivre(ids);
    };
    faire(moins(1));
    faire(plus(1), ['n1']);
    faire(plus(0, 2), ['n2', 'n3']);
    faire(moins(4));
    faire(moins(0));
    expect(feuille.lignes).toEqual(['n3', 'l1', 'n1', 'l4']);
    signales.push(plus(0), plus(4), moins(0, 1), moins(1), plus(1));
    expect(ordre.defaire()).toBe(true);
    expect(feuille.lignes).toEqual(['l1', 'l2', 'l3', 'l4']);
  });

  it('un mouvement inconnu en refermant garde la place des autres lignes', () => {
    const { feuille, signales, ordre } = ecran();
    signales.push(plus(2));
    expect(ordre.defaire()).toBe(true);
    expect(feuille.lignes.filter((id) => /^l\d$/.test(id))).toEqual(['l1', 'l2', 'l3', 'l4']);
    expect(feuille.lignes.indexOf('l3')).toBe(3);
  });

  it('ignore une feuille que Grolot ne connaît pas', () => {
    const { feuille, signales, ordre } = ecran();
    signales.push({ ...plus(0), ws: 'autre' });
    expect(ordre.suivre(['n1'])).toBe(true);
    expect(feuille.lignes).toHaveLength(4);
  });
});
