import { describe, expect, it } from 'vitest';
import { debordements, type Tete } from '../../lib/grolot/debordements';
import type { CelluleLue } from '../../lib/grolot/editeur';

const SUITE = '=SUITE(A1)';
const tete = (ligne: number, m: string): Tete => ({ ligne, colonne: 2, cellule: { t: 'n', v: '1', f: SUITE, m } });
const suite = (f = SUITE): CelluleLue => ({ t: 'n', v: '2', f });
/** Écran : la formule en ligne 1, colonne 2, avec cette étendue ; sans étendue, une autre la remplit. */
const ecran = (m?: string, f = SUITE) => new Map([['1:2', { ...suite(f), ...(m ? { m } : {}) }]]);

describe('cases gagnées et perdues par une formule que personne n’a touchée', () => {
  it.each<[string, Tete, Map<string, CelluleLue>, number[], number[]]>([
    ['elle grandit', tete(1, '2x1d'), ecran('3x1d'), [1, 2, 3], [1, 2]],
    ['elle rétrécit', tete(1, '3x1d'), ecran('1x1d'), [1], [1, 2, 3]],
    ['son étendue n’est pas encore enregistrée', tete(1, '?'), ecran('2x1d'), [1, 2], [1]],
    ['fixe, elle ne change que saisie', tete(1, '2x1'), ecran('3x1'), [], []],
    ['une autre formule a pris sa case', tete(1, '2x1d'), ecran('3x1d', '=AUTRE()'), [], []],
    ['une autre la remplit : ses cases ne sont plus à elle', tete(1, '3x1d'), ecran(), [], []],
    ['sa case est vide', tete(1, '3x1d'), new Map(), [], []],
  ])('%s', (_titre, connue, montrees, gagnees, perdues) => {
    const { gagnee, perdue } = debordements([connue], montrees);
    const lignes = [0, 1, 2, 3, 4, 5];
    expect(lignes.filter((ligne) => gagnee(ligne, 2))).toEqual(gagnees);
    expect(lignes.filter((ligne) => perdue(ligne, 2))).toEqual(perdues);
    expect([gagnee(1, 3), perdue(1, 3)]).toEqual([false, false]);
  });

  it.each<[string, [number, number], CelluleLue | undefined, boolean]>([
    ['remplie par elle', [5, 2], suite(), true],
    ['remplie par une autre formule', [5, 2], suite('=AUTRE()'), false],
    ['première case d’une même formule', [5, 2], { ...suite(), m: '1x1d' }, false],
    ['au-dessus d’elle', [0, 2], suite(), false],
    ['ni sous elle ni à sa droite', [5, 4], suite(), false],
    ['vide', [5, 2], undefined, false],
  ])(
    'case écartée de son étendue par une ligne rendue au milieu : %s',
    (_titre, [ligne, colonne], portait, attendu) => {
      const { perdue } = debordements([tete(1, '3x1d')], ecran('3x1d'));
      expect(perdue(ligne, colonne, portait)).toBe(attendu);
    },
  );
});
