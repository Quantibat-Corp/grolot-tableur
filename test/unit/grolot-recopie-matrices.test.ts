import { describe, expect, it } from 'vitest';
import { installerRecopieMatrices } from '../../lib/grolot/recopie-matrices';

type Zone = { r1: number; c1: number; r2: number; c2: number };

/**
 * Moteur réduit : recopier copie les cases de la source, puis écrit la première sur trois lignes, comme une étendue fixe.
 * `D1` porte une formule sur trois lignes, dynamique si `cm` ; `copies` garde les cases copiées, `ecrites` les écritures.
 */
function moteur(cm: number | null = 1) {
  const copies: string[] = [];
  const ecrites: any[][] = [];
  const formule = (ref: Zone): any => ({
    ref,
    getCm: () => cm,
    getArrayFormulaRef: () => ref,
    setArrayFormulaRef(this: any, posee: Zone) {
      this.ref = posee;
    },
    parent: { nRow: 0, nCol: 3 },
    clone(this: any) {
      return { ...this };
    },
  });
  class Cell {
    contenu = 'formule';
    posee: any;
    constructor(
      public nRow: number,
      public nCol: number,
    ) {
      this.posee = nRow < 3 ? formule({ r1: 0, c1: 3, r2: 2, c2: 3 }) : null;
    }
    getFormulaParsed() {
      return this.posee;
    }
    duplicate() {
      return new Cell(this.nRow, this.nCol);
    }
    setFormulaInternal() {
      this.posee = null;
      this.contenu = 'valeur';
    }
    cleanText() {
      this.contenu = 'vide';
    }
    setValue() {}
  }
  class Range {
    constructor(public bbox: Zone & { contains: (c: number, r: number) => boolean }) {}
    promote(retour: string) {
      const sources = Array.from({ length: this.bbox.r2 - this.bbox.r1 + 1 }, (_, i) =>
        new Cell(this.bbox.r1 + i, 3).duplicate(),
      );
      for (const { nRow, posee, contenu } of sources)
        copies.push(`${nRow} ${posee ? `${posee.ref.r1}:${posee.ref.r2}` : contenu}`);
      sources[0].getFormulaParsed()?.clone();
      this.setValue('=SUITE()', null, null, { r1: 5, c1: 3, r2: 7, c2: 3 });
      this.setValue('texte');
      return retour;
    }
    setValue(...args: any[]) {
      ecrites.push(args);
    }
  }
  const zone = (r1: number, r2: number) => ({
    ...{ r1, c1: 3, r2, c2: 3 },
    contains: (c: number, r: number) => c === 3 && r1 <= r && r <= r2,
  });
  class Plage implements Zone {
    constructor(
      public c1: number,
      public r1: number,
      public c2: number,
      public r2: number,
    ) {}
  }
  const win = { Asc: { Range: Plage }, AscCommonExcel: { Cell, Range } };
  return { win, Cell, Range, copies, ecrites, zone };
}

describe('recopie d’une formule sur plusieurs cases', () => {
  it.each([
    ['depuis sa première case : elle s’étend d’elle-même', 0, 2, ['0 0:0', '1 vide', '2 vide']],
    ['sans sa première case : la valeur seule', 1, 2, ['1 valeur', '2 valeur']],
    ['une case hors de l’étendue', 3, 3, ['3 formule']],
  ])('%s', (_titre, r1, r2, attendues) => {
    const { win, Range, copies, zone } = moteur();
    expect(installerRecopieMatrices(win) && installerRecopieMatrices(win)).toBe(true);
    expect(new Range(zone(r1, r2)).promote('recopiée')).toBe('recopiée');
    expect(copies).toEqual(attendues);
  });

  it('la copie est posée comme une formule dynamique, et elle seule', () => {
    const { win, Range, ecrites, zone } = moteur();
    installerRecopieMatrices(win);
    new Range(zone(0, 2)).promote('');
    const range = { r1: 5, c1: 3, r2: 7, c2: 3 };
    expect(ecrites[0][5]).toEqual({ range });
    expect(ecrites[1]).toEqual(['texte']);
  });

  it('une étendue fixe est recopiée comme par le moteur', () => {
    const { win, Range, copies, ecrites, zone } = moteur(null);
    installerRecopieMatrices(win);
    new Range(zone(0, 2)).promote('');
    expect(copies).toEqual(['0 0:2', '1 0:2', '2 0:2']);
    expect(ecrites[0]).toHaveLength(4);
  });

  it('rend au moteur ses fonctions, même quand la recopie échoue', () => {
    const { win, Cell, Range, zone } = moteur();
    const { duplicate } = Cell.prototype;
    const { setValue } = Range.prototype;
    Range.prototype.promote = () => {
      throw new Error('recopie refusée');
    };
    installerRecopieMatrices(win);
    expect(() => new Range(zone(0, 2)).promote('')).toThrow('recopie refusée');
    expect([Cell.prototype.duplicate, Range.prototype.setValue]).toEqual([duplicate, setValue]);
  });

  it('sans les fonctions du moteur qu’il corrige, il ne change rien', () => {
    expect(installerRecopieMatrices({})).toBe(false);
  });
});
