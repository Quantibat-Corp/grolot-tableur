import { describe, expect, it } from 'vitest';
import { memeFeuille, voisinesGardees } from '../../lib/grolot/controle-ecriture';
import type { CelluleLue, FeuilleLue } from '../../lib/grolot/editeur';

const feuille = (cellules: Record<string, CelluleLue>, extra: Partial<FeuilleLue> = {}): FeuilleLue => ({
  id: '1',
  nom: 'Métré',
  masquee: false,
  lignes: 3,
  colonnes: 3,
  hauteurs: new Map(),
  largeurs: new Map(),
  lignesMasquees: new Set(),
  lignesFiltrees: new Set(),
  colonnesMasquees: new Set(),
  cellules: new Map(Object.entries(cellules)),
  niveauxLignes: new Map(),
  niveauxColonnes: new Map(),
  fusions: [],
  volets: {},
  validations: [],
  sourcesValidations: [],
  ...extra,
});
const MURS: CelluleLue = { t: 's', v: 'Murs' };
const SOMME: CelluleLue = { t: 'n', v: '3', f: '=1+2' };

describe('contrôle d’une écriture de Grolot', () => {
  it('accepte la même feuille, formules recalculées et hauteurs ajustées comprises', () => {
    const ecrite = feuille({ '0:0': MURS, '1:0': SOMME });
    const finale = feuille({ '1:0': { ...SOMME, v: '9' }, '0:0': { ...MURS } }, { hauteurs: new Map([[0, 30]]) });
    expect(memeFeuille(ecrite, finale)).toBe(true);
  });

  it('ne prend pas pour une perte une case vide créée par l’éditeur au format de sa ligne', () => {
    const heritee: CelluleLue = { t: 'n', v: '', s: { va: 'top' } };
    expect(memeFeuille(feuille({ '0:0': MURS }), feuille({ '0:0': MURS, '0:1': heritee }))).toBe(true);
    expect(memeFeuille(feuille({ '0:0': MURS }), feuille({ '0:0': MURS, '0:1': { ...heritee, n: 'Note' } }))).toBe(
      false,
    );
  });

  it('ne compte ni l’ordre des fusions, ni les choix qu’une liste lit dans d’autres cases', () => {
    const fusions = [
      { r1: 0, c1: 0, r2: 0, c2: 1 },
      { r1: 2, c1: 0, r2: 2, c2: 1 },
    ];
    const lue = (valeurs: string[], extra: Partial<FeuilleLue>) =>
      feuille(
        { '0:0': MURS },
        { validations: [{ r1: 1, c1: 1, r2: 1, c2: 1, valeurs }], sourcesValidations: ['1:1:1:1 A1:A2'], ...extra },
      );
    expect(memeFeuille(lue(['a'], { fusions }), lue(['b'], { fusions: [...fusions].reverse() }))).toBe(true);
  });

  it('laisse une formule remplir plus ou moins de cases, jamais une autre case changer', () => {
    const f = '=_xlfn.SEQUENCE(A1)';
    const suite = (nombre: number, extra: Record<string, CelluleLue> = {}) =>
      feuille({
        ...Object.fromEntries(
          Array.from({ length: nombre }, (_, r): [string, CelluleLue] => [
            `${r}:1`,
            { t: 'n', v: String(r + 1), f, ...(r ? {} : { m: `${nombre}x1d` }) },
          ]),
        ),
        ...extra,
      });
    expect(memeFeuille(suite(2), suite(3))).toBe(true);
    expect(memeFeuille(suite(3), suite(1))).toBe(true);
    expect(memeFeuille(suite(2), suite(3, { '0:2': MURS }))).toBe(false);
    expect(memeFeuille(suite(2), feuille({ '0:1': MURS }))).toBe(false);
  });

  it.each<[string, Record<string, CelluleLue>, Partial<FeuilleLue>]>([
    ['une valeur', { '0:0': { t: 's', v: 'Sols' }, '1:0': SOMME }, {}],
    ['une formule', { '0:0': MURS, '1:0': { t: 'n', v: '3' } }, {}],
    ['une case', { '0:0': MURS }, {}],
    ['une case de plus', { '0:0': MURS, '1:0': SOMME, '2:0': MURS }, {}],
    ['une place', { '0:0': MURS, '2:0': SOMME }, {}],
    ['un style', { '0:0': { ...MURS, s: { b: true } }, '1:0': SOMME }, {}],
    ['une note', { '0:0': { ...MURS, n: 'Voir CCTP' }, '1:0': SOMME }, {}],
    ['un nom', { '0:0': MURS, '1:0': SOMME }, { nom: 'Feuil1' }],
    ['une feuille masquée', { '0:0': MURS, '1:0': SOMME }, { masquee: true }],
    ['une ligne masquée', { '0:0': MURS, '1:0': SOMME }, { lignesMasquees: new Set([1]) }],
    ['une colonne masquée', { '0:0': MURS, '1:0': SOMME }, { colonnesMasquees: new Set([1]) }],
    ['un niveau du plan', { '0:0': MURS, '1:0': SOMME }, { niveauxLignes: new Map([[1, 1]]) }],
    ['une fusion', { '0:0': MURS, '1:0': SOMME }, { fusions: [{ r1: 0, c1: 0, r2: 0, c2: 1 }] }],
    ['des volets', { '0:0': MURS, '1:0': SOMME }, { volets: { l: 1 } }],
    ['une liste de validation', { '0:0': MURS, '1:0': SOMME }, { sourcesValidations: ['0:0:0:0 "Oui"'] }],
  ])('voit la perte d’une seule chose : %s', (_, cellules, extra) => {
    expect(memeFeuille(feuille({ '0:0': MURS, '1:0': SOMME }), feuille(cellules, extra))).toBe(false);
  });
});

describe('cases que Grolot n’a pas écrites', () => {
  const avant = new Map<string, CelluleLue>([
    ['l1|c1', MURS],
    ['l2|c1', { t: 's', v: 'Sols' }],
    ['l2|c2', SOMME],
    ['l3|c1', { t: 's', v: '' }],
  ]);
  const copie = (sols: string) => ({
    lignes: ['n1', 'l1', 'l2', 'l3'],
    colonnes: ['c1', 'c2'],
    cellules: new Map<string, CelluleLue>([
      ['l1|c1', MURS],
      ['l2|c1', { t: 's', v: sols }],
      ['l2|c2', { ...SOMME, f: '=1+3' }],
    ]),
  });

  it('restent sous leur ligne, formules à part', () => {
    expect(voisinesGardees(avant, copie('Sols'), new Set())).toBe(true);
    expect(voisinesGardees(avant, copie('Murs'), new Set())).toBe(false);
  });

  it('une case écrite ou retirée peut changer', () => {
    expect(voisinesGardees(avant, copie('Plafonds'), new Set(['l2|c1']))).toBe(true);
    const sansL2 = { ...copie(''), lignes: ['n1', 'l1', 'l3'], cellules: new Map([['l1|c1', MURS]]) };
    expect(voisinesGardees(avant, sansL2, new Set())).toBe(true);
  });
});
