import { describe, expect, it } from 'vitest';
import {
  cibleAlignement,
  ecritureVers,
  feuilleDecrite,
  feuilleDeDepartEnregistree,
  type InstantaneFeuille,
} from '../../lib/grolot/alignement';

const feuille = (extra: Partial<InstantaneFeuille> = {}): InstantaneFeuille => ({
  id: 'f',
  nom: 'DPGF',
  position: 0,
  masquee: false,
  lignes: [{ id: 'l1', p: 0, ps: 0, h: null, m: false }],
  colonnes: [{ id: 'c1', p: 0, ps: 0, w: null, m: false }],
  cellules: [{ l: 'l1', c: 'c1', t: 's', v: 'a', s: { b: true } }],
  ...extra,
});

describe('alignement d’un fichier ouvert', () => {
  const fichier = {
    t: 's' as const,
    v: 'Total',
    s: { b: true, bd: { t: ['thin', '000000'] as ['thin', string] } },
    n: 'note',
  };

  it('rend la cellule enregistrée quand la feuille décrit sa mise en forme', () => {
    expect(cibleAlignement(fichier, { t: 's', v: 'Total HT', s: { i: true } }, true)).toEqual({
      t: 's',
      v: 'Total HT',
      s: { i: true },
    });
    expect(cibleAlignement(fichier, undefined, true)).toBeUndefined();
  });

  it('garde l’étendue d’une formule matricielle du fichier que Grolot n’a pas enregistrée, sur la même formule', () => {
    const matrice = { t: 'n' as const, v: '6', f: '=MAX(A2:A4*2)', m: '1x1' };
    const simple = { t: 'n' as const, v: '6', f: '=max(A2:A4*2)' };
    expect(cibleAlignement(matrice, simple, true)).toEqual({ ...simple, m: '1x1' });
    expect(cibleAlignement(matrice, { ...simple, f: '=MAX(A2:A4)' }, true)).toEqual({ ...simple, f: '=MAX(A2:A4)' });
    expect(ecritureVers(undefined, { ...simple, m: '3x1d' })).toEqual({ ...simple, m: '3x1d' });
  });

  it('garde bordures, notes et liens du fichier tant que Grolot ne les connaît pas', () => {
    expect(cibleAlignement(fichier, { t: 's', v: 'Total HT', s: { b: true } }, false)).toEqual({
      t: 's',
      v: 'Total HT',
      s: { bd: { t: ['thin', '000000'] }, b: true },
      n: 'note',
    });
    expect(cibleAlignement(fichier, undefined, false)).toEqual({
      t: 's',
      v: '',
      s: { bd: { t: ['thin', '000000'] } },
      n: 'note',
    });
  });

  it("n'écrit que ce qui change", () => {
    expect(ecritureVers(fichier, { ...fichier, v: 'Total HT' })).toEqual({ t: 's', v: 'Total HT' });
    expect(ecritureVers(fichier, { t: 's', v: 'Total' })).toEqual({ t: 's', v: 'Total', s: {}, n: '' });
    expect(ecritureVers(fichier, undefined)).toEqual({ t: 's', v: '', s: {}, n: '' });
  });

  it('reconnaît une feuille enregistrée qui décrit sa mise en forme et sa disposition', () => {
    expect(feuilleDecrite(feuille())).toBe(false);
    expect(feuilleDecrite(feuille({ fusions: [{ l1: 'l1', c1: 'c1', l2: 'l1', c2: 'c1' }] }))).toBe(true);
    expect(feuilleDecrite(feuille({ volets: { l: 1 } }))).toBe(true);
    expect(feuilleDecrite(feuille({ lignes: [{ id: 'l1', p: 0, ps: 0, h: null, m: false, o: 1 }] }))).toBe(true);
    expect(
      feuilleDecrite(
        feuille({ cellules: [{ l: 'l1', c: 'c1', t: 's', v: '', s: { bd: { b: ['thin', '000000'] } } }] }),
      ),
    ).toBe(true);
  });
});

describe('feuille de départ d’un fichier vide enregistrée dans Grolot', () => {
  const vide = feuille({ id: 'depart', nom: 'Sheet1', role: 'libre', lignes: [], colonnes: [], cellules: [] });
  const metre = feuille({ id: 'metre', nom: 'Métré', role: 'metre' });
  const trouvee = (...feuilles: InstantaneFeuille[]) => feuilleDeDepartEnregistree({ feuilles }, 'Sheet1')?.id;

  it('se reconnaît à son nom et à son vide', () => {
    expect(trouvee(vide, metre)).toBe('depart');
    expect(trouvee({ ...vide, nom: 'Notes' }, metre)).toBeUndefined();
    expect(trouvee({ ...vide, lignes: metre.lignes }, metre)).toBeUndefined();
    expect(trouvee({ ...vide, role: 'acheteur' }, metre)).toBeUndefined();
  });

  it('reste si une formule la cite ou si aucune autre feuille n’est affichée', () => {
    const cite = feuille({
      id: 'metre',
      nom: 'Métré',
      cellules: [{ l: 'l1', c: 'c1', t: 'n', v: '0', f: '=sheet1!A1' }],
    });
    expect(trouvee(vide, cite)).toBeUndefined();
    const lie = feuille({
      id: 'metre',
      nom: 'Métré',
      cellules: [{ l: 'l1', c: 'c1', t: 's', v: 'a', h: '#Sheet1!A1' }],
    });
    expect(trouvee(vide, lie)).toBeUndefined();
    expect(trouvee(vide)).toBeUndefined();
    expect(trouvee(vide, { ...metre, masquee: true })).toBeUndefined();
  });
});
