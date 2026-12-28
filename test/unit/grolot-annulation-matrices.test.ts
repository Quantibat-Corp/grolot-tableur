import { describe, expect, it } from 'vitest';
import { installerAnnulationMatrices } from '../../lib/grolot/annulation-matrices';

const [POSEE, EFFACEE] = [1, 2];

/** Moteur réduit : une case, l'historique des formules posées sur plusieurs cases, et leur annulation. */
function moteur({ cm = null, vm = null }: { cm?: number | null; vm?: number | null } = {}) {
  const [notes, ecrites, rejouees]: any[][] = [[], [], []];
  class UndoRedoArrayFormula {
    constructor(public wb: any) {}
    UndoRedo(...donnees: any[]) {
      rejouees.push(donnees);
    }
  }
  const ws = {
    _getCellNoEmpty: (_r: number, _c: number, suite: (cellule: any) => void) =>
      suite({ getFormulaParsed: () => ({ getCm: () => cm, getVm: () => vm }) }),
    getRange3: (...plage: number[]) => ({ setValue: (...args: any[]) => ecrites.push([plage, args]) }),
  };
  const wbModel = { getWorksheetById: (id: string) => (id === 'f' ? ws : null) };
  const gestes = new UndoRedoArrayFormula(wbModel);
  const History = { Add: (...note: any[]) => notes.push(note) };
  const win = {
    Asc: { editor: { wbModel } },
    AscCH: { historyitem_ArrayFromula_AddFormula: POSEE, historyitem_ArrayFromula_DeleteFormula: EFFACEE },
    AscCommon: { History },
    AscCommonExcel: {
      UndoRedoArrayFormula,
      g_oUndoRedoArrayFormula: gestes,
      Cell: class {
        setValue() {}
      },
    },
  };
  return { win, gestes, History, notes, ecrites, rejouees };
}
const range = { r1: 1, c1: 4, r2: 3, c2: 4 };

describe('annulation des formules sur plusieurs cases', () => {
  it('une formule collée ou recopiée est notée avec ce qu’elle suit, pour être rétablie telle quelle', () => {
    const { win, gestes, History, notes } = moteur({ cm: 1, vm: 2 });
    expect(installerAnnulationMatrices(win) && installerAnnulationMatrices(win)).toBe(true);
    History.Add(gestes, POSEE, 'f', null, { range, formula: '=SEQUENCE(3)' });
    expect(notes[0][4]).toEqual({ range, formula: '=SEQUENCE(3)', cmIndex: 1, vmIndex: 2 });
  });

  it.each([
    ['une étendue fixe', { cm: null }, POSEE, {}],
    ['une formule déjà décrite', { cm: 5 }, POSEE, { cmIndex: 1 }],
    ['une formule effacée', { cm: 5 }, EFFACEE, {}],
  ])('%s est notée telle quelle', (_titre, posee, type, decrite) => {
    const { win, gestes, History, notes } = moteur(posee);
    installerAnnulationMatrices(win);
    const donnees = { range, formula: '=A1:A3*2', ...decrite };
    History.Add(gestes, type, 'f', null, { ...donnees });
    History.Add({}, POSEE, 'f', null, { ...donnees });
    expect(notes.map((note) => note[4])).toEqual([donnees, donnees]);
  });

  it('annuler l’effacement d’une étendue fixe la rend fixe ; le reste suit le moteur', () => {
    const { win, gestes, ecrites, rejouees } = moteur();
    installerAnnulationMatrices(win);
    const fixe = { range, formula: '=A1:A3*2', cmIndex: null, vmIndex: null };
    gestes.UndoRedo(EFFACEE, fixe, 'f', true);
    expect(ecrites).toEqual([
      [
        [1, 4, 3, 4],
        ['=A1:A3*2', null, null, range, null, null],
      ],
    ]);
    gestes.UndoRedo(EFFACEE, { ...fixe, cmIndex: 1 }, 'f', true);
    gestes.UndoRedo(EFFACEE, fixe, 'f', false);
    gestes.UndoRedo(POSEE, fixe, 'f', true);
    expect([ecrites.length, rejouees.length]).toEqual([1, 3]);
  });

  it('sans les fonctions du moteur qu’il corrige, il ne change rien', () => {
    const { win } = moteur();
    expect(installerAnnulationMatrices({})).toBe(false);
    expect(installerAnnulationMatrices({ ...win, AscCommon: {} })).toBe(false);
  });
});
