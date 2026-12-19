import { describe, expect, it } from 'vitest';
import {
  aEcrire,
  cibleAlignement,
  ecritureVers,
  feuilleDecrite,
  type InstantaneFeuille,
} from '../../lib/grolot/application';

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

describe('opérations de Grolot', () => {
  it('laisse en place ce que la cellule ne décrit pas et retire ce qui est vide', () => {
    expect(aEcrire({ l: 'l', c: 'c', t: 'n', v: '12' })).toEqual({ t: 'n', v: '12' });
    expect(aEcrire({ l: 'l', c: 'c', t: 's', v: '', s: {}, n: '', h: '' })).toEqual({
      t: 's',
      v: '',
      s: {},
      n: '',
      h: '',
    });
    expect(aEcrire({ l: 'l', c: 'c', t: 's', v: 'x', s: { b: true }, n: 'note' })).toEqual({
      t: 's',
      v: 'x',
      s: { b: true },
      n: 'note',
    });
  });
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
