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
  /** Une saisie part de la case active ; avec Ctrl, elle prend les cases sélectionnées. */
  class WorksheetView {
    model = worksheet;
    choisie: ReturnType<typeof plage> | null = null;
    getSelectedRange() {
      return new Range(this.choisie!);
    }
    _saveCellValueAfterEdit(_active: Range, texte: string, touches: { ctrlKey?: boolean } = {}) {
      const choisie = this.choisie!;
      const etendue = touches.ctrlKey ? (choisie.isOneCell() ? remplie : choisie) : null;
      return new Range(etendue ?? _active.bbox).setValue(texte, null, null, etendue, null, null);
    }
  }
  const vue = new WorksheetView();
  const valider = (choisie: ReturnType<typeof plage>, touches: object) => {
    vue.choisie = choisie;
    const active = plage(choisie.r1, choisie.c1, choisie.r1, choisie.c1);
    return vue._saveCellValueAfterEdit(new Range(active), '=SUM(A1:A3*2)', touches);
  };
  return { win: { AscCommonExcel: { Range, WorksheetView } }, Range, valider, ecrites };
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
    const { win, Range, valider, ecrites } = moteur();
    installerSaisieEtendues(win);
    expect(valider(sur, matrice)).toBe('écrite');
    expect(ecrites).toEqual([{ sur: expect.objectContaining({ r1: sur.r1, r2: sur.r2 }), etendue: sur }]);
    // La saisie d'après n'en garde rien.
    new Range(autre).setValue('=A1:A3*2', null, null, autre, null, null);
    expect(ecrites[1]).toEqual({ sur: autre, etendue: autre });
  });

  it.each([
    ['dans une étendue fixe', false, plage(5, 4, 5, 4), matrice, autre],
    ['sur toute l’étendue sélectionnée', true, autre, matrice, autre],
    ['sur plus de cases que l’étendue', true, plage(3, 4, 8, 5), matrice, plage(3, 4, 8, 5)],
    ['par Entrée seule', true, plage(5, 4, 5, 4), {}, null],
  ])('validée %s, elle s’écrit comme le moteur le veut', (_cas, dynamique, sur, touches, etendue) => {
    const { win, valider, ecrites } = moteur(autre, dynamique);
    installerSaisieEtendues(win);
    valider(sur, touches);
    // Une plage se compare par ses bornes : ses méthodes diffèrent d'un exemplaire à l'autre.
    const bornes = ({ r1, c1, r2, c2 }: Plage) => [r1, c1, r2, c2];
    expect(ecrites.map((ecrite) => bornes(ecrite.sur))).toEqual([bornes(etendue ?? sur)]);
    expect(ecrites.map((ecrite) => ecrite.etendue && bornes(ecrite.etendue))).toEqual([etendue && bornes(etendue)]);
  });

  it('ne s’installe pas sur un moteur inconnu', () => {
    expect([installerSaisieEtendues({}), installerSaisieEtendues(null)]).toEqual([false, false]);
  });
});
