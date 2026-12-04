import { describe, expect, it } from 'vitest';
import type { FeuilleLue } from '../../lib/grolot/editeur';
import { celluleEgale, Ombre } from '../../lib/grolot/ombre';

function feuilleLue(cellules: Record<string, any>, extra: Partial<FeuilleLue> = {}): FeuilleLue {
  let lignes = 0;
  let colonnes = 0;
  for (const position of Object.keys(cellules)) {
    const [r, c] = position.split(':').map(Number);
    lignes = Math.max(lignes, r + 1);
    colonnes = Math.max(colonnes, c + 1);
  }
  return {
    id: 'ws-1',
    nom: 'DPGF',
    masquee: false,
    lignes,
    colonnes,
    hauteurs: new Map(),
    largeurs: new Map(),
    lignesMasquees: new Set(),
    colonnesMasquees: new Set(),
    cellules: new Map(Object.entries(cellules)),
    ...extra,
  };
}

describe('Grolot shadow workbook', () => {
  it('creates a sheet with its rows, columns and cells', () => {
    const ombre = new Ombre();
    const { feuille, ops } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'N°' }, '1:1': { t: 'n', v: '12' } }), 0);
    expect(ops.map((op) => op.op)).toEqual(['feuille.creer', 'lignes.inserer', 'colonnes.inserer', 'cellules.ecrire']);
    expect(feuille.lignes).toHaveLength(2);
    expect(ombre.exporter(feuille).cellules).toHaveLength(2);
  });

  it('reports only changed and cleared cells', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '0:1': { t: 'n', v: '1' } }), 0);
    const ops = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'b' } }, { lignes: 1, colonnes: 2 }));
    expect(ops).toHaveLength(1);
    const ecritures = ops[0].cellules;
    expect(ecritures).toHaveLength(2);
    expect(ecritures.find((c: any) => c.c === feuille.colonnes[0]).v).toBe('b');
    expect(ecritures.find((c: any) => c.c === feuille.colonnes[1]).v).toBe('');
  });

  it('keeps cell identity across an inserted row', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '1:0': { t: 's', v: 'b' } }), 0);
    const ligneB = feuille.lignes[1];
    const ops: any[] = [];
    ombre.structure({ type: 'lignes+', ws: 'ws-1', position: 1, nombre: 1 }, ops);
    expect(ops[0]).toMatchObject({ op: 'lignes.inserer', position: 1 });
    expect(feuille.lignes[2]).toBe(ligneB);
    const ecarts = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'a' }, '2:0': { t: 's', v: 'b' } }));
    expect(ecarts).toEqual([]);
  });

  it('drops the cells of deleted columns', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '0:1': { t: 's', v: 'b' } }), 0);
    const ops: any[] = [];
    ombre.structure({ type: 'colonnes-', ws: 'ws-1', debut: 0, fin: 0 }, ops);
    expect(ops[0].op).toBe('colonnes.supprimer');
    expect(ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'b' } }))).toEqual([]);
  });

  it('compares formulas by text and numbers by value', () => {
    expect(celluleEgale({ t: 'n', v: '1', f: '=A1' }, { t: 'n', v: '2', f: '=a1' })).toBe(true);
    expect(celluleEgale({ t: 'n', v: '125' }, { t: 'n', v: '125.0' })).toBe(true);
    expect(celluleEgale({ t: 's', v: 'x', s: { b: true } }, { t: 's', v: 'x' })).toBe(false);
  });
});
