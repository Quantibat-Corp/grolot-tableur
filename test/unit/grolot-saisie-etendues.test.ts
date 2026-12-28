import { describe, expect, it } from 'vitest';
import { installerSaisieEtendues } from '../../lib/grolot/saisie-etendues';

type Plage = { r1: number; c1: number; r2: number; c2: number };
const plage = (r1: number, c1: number, r2: number, c2: number) => ({
  r1,
  c1,
  r2,
  c2,
  isEqual: (p: Plage) => p.r1 === r1 && p.c1 === c1 && p.r2 === r2 && p.c2 === c2,
});

/** Écritures reçues par le moteur : la plage écrite, et celle donnée à la formule. */
function moteur() {
  const ecrites: { sur: Plage; etendue: Plage | null }[] = [];
  const worksheet = { getRange3: (...bornes: [number, number, number, number]) => new Range(plage(...bornes)) };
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
  return { win: { AscCommonExcel: { Range } }, Range, ecrites };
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

  it('ne s’installe pas sur un moteur inconnu', () => {
    expect([installerSaisieEtendues({}), installerSaisieEtendues(null)]).toEqual([false, false]);
  });
});
