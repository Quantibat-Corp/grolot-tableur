import { describe, expect, it } from 'vitest';
import { installerSaisieEtendues } from '../../lib/grolot/saisie-etendues';

type Plage = { r1: number; c1: number; r2: number; c2: number };
const plage = (r1: number, c1: number, r2: number, c2: number) => ({
  r1,
  c1,
  r2,
  c2,
  isOneCell: () => r1 === r2 && c1 === c2,
  isEqual: (p: Plage) => p.r1 === r1 && p.c1 === c1 && p.r2 === r2 && p.c2 === c2,
});

/**
 * Écritures reçues par le moteur : la plage écrite, et celle donnée à la formule. Validée, une saisie s'écrit sur toute
 * l'étendue `remplie`, dynamique ou fixe, où se trouve sa case.
 */
function moteur(remplie = plage(4, 4, 6, 4), dynamique = true) {
  const ecrites: { sur: Plage; etendue: Plage | null }[] = [];
  const worksheet = {
    getRange3: (...bornes: [number, number, number, number]) => new Range(plage(...bornes)),
    _getCellNoEmpty: (_l: number, _c: number, suite: (cellule: any) => void) =>
      suite({ getFormulaParsed: () => ({ getCm: () => (dynamique ? 1 : null) }) }),
  };
  class Range {
    worksheet = worksheet;
    constructor(public bbox: ReturnType<typeof plage>) {}
    setValue(
      _texte: string,
      _suite: unknown,
      _colle: unknown,
      etendue: Plage | null,
      _lien?: unknown,
      _place?: unknown,
    ) {
      ecrites.push({ sur: this.bbox, etendue });
      return 'écrite';
    }
  }
  class WorksheetView {
    model = worksheet;
    _saveCellValueAfterEdit(tapee: Range, texte: string, touches: { ctrlKey?: boolean } = {}) {
      const etendue = touches.ctrlKey ? remplie : null;
      return new Range(etendue ?? tapee.bbox).setValue(texte, null, null, etendue, null, null);
    }
  }
  return { win: { AscCommonExcel: { Range, WorksheetView } }, Range, vue: new WorksheetView(), ecrites };
}

describe('installerSaisieEtendues', () => {
  const autre = plage(4, 4, 6, 4);
  const tapee = plage(6, 4, 6, 4);
  const voulue = plage(6, 4, 7, 4);

  it('sans la place de s’étendre, une formule tapée dans l’étendue d’une autre reste sur sa case', () => {
    const { win, Range, ecrites } = moteur();
    expect(installerSaisieEtendues(win) && installerSaisieEtendues(win)).toBe(true);
    const options = { range: tapee, beforeSpillRange: voulue };
    expect(new Range(autre).setValue('=SEQUENCE(2)', null, null, autre, null, options)).toBe('écrite');
    expect(ecrites).toEqual([{ sur: expect.objectContaining({ r1: 6, r2: 6 }), etendue: tapee }]);
  });

  it.each([
    ['avec la place', plage(6, 4, 7, 4), { range: plage(6, 4, 7, 4), beforeSpillRange: null }],
    ['sur une case à elle', tapee, { range: tapee, beforeSpillRange: voulue }],
    ['fixe, sur toute son étendue', autre, undefined],
  ])('laisse le moteur écrire une formule %s', (_cas, sur, options) => {
    const { win, Range, ecrites } = moteur();
    installerSaisieEtendues(win);
    new Range(sur).setValue('=SEQUENCE(2)', null, null, sur, null, options);
    expect(ecrites).toEqual([{ sur, etendue: sur }]);
  });

  const matrice = { ctrlKey: true, shiftKey: true };
  it.each([
    ['sa première case', plage(4, 4, 4, 4)],
    ['une case du milieu', plage(5, 4, 5, 4)],
  ])('validée par Ctrl+Maj+Entrée dans %s d’une formule dynamique, elle reste sur la case tapée', (_cas, sur) => {
    const { win, Range, vue, ecrites } = moteur();
    installerSaisieEtendues(win);
    expect(vue._saveCellValueAfterEdit(new Range(sur), '=SUM(A1:A3*2)', matrice)).toBe('écrite');
    expect(ecrites).toEqual([{ sur: expect.objectContaining({ r1: sur.r1, r2: sur.r2 }), etendue: sur }]);
    // La saisie d'après n'en garde rien.
    new Range(autre).setValue('=A1:A3*2', null, null, autre, null, null);
    expect(ecrites[1]).toEqual({ sur: autre, etendue: autre });
  });

  it.each([
    ['dans une étendue fixe', false, plage(5, 4, 5, 4), matrice, autre],
    ['sur toute l’étendue sélectionnée', true, autre, matrice, autre],
    ['par Entrée seule', true, plage(5, 4, 5, 4), {}, null],
  ])('validée %s, elle s’écrit comme le moteur le veut', (_cas, dynamique, sur, touches, etendue) => {
    const { win, Range, vue, ecrites } = moteur(autre, dynamique);
    installerSaisieEtendues(win);
    vue._saveCellValueAfterEdit(new Range(sur), '=SUM(A1:A3*2)', touches);
    expect(ecrites).toEqual([{ sur: etendue ?? sur, etendue }]);
  });

  it('ne s’installe pas sur un moteur inconnu', () => {
    expect([installerSaisieEtendues({}), installerSaisieEtendues(null)]).toEqual([false, false]);
  });
});
