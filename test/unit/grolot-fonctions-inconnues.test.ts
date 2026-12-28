import { describe, expect, it } from 'vitest';
import { installerFonctionsInconnues } from '../../lib/grolot/fonctions-inconnues';

/** Moteur réduit : verrouillé, il laisse sans valeur une formule à fonction inconnue ou ajoutée par une extension. */
function moteur() {
  const excel: any = { g_LockCustomFunctionRecalculate: false };
  excel.parserFormula = class {
    value: string | null = null;
    constructor(public unknownOrCustomFunction: string | null) {}
    calculate(valeur = '#NAME?') {
      if (excel.g_LockCustomFunctionRecalculate && this.unknownOrCustomFunction) return undefined;
      if (valeur === 'panne') throw new Error(valeur);
      this.value = valeur;
      return this.value;
    }
  };
  const customFunctionEngine = { getFunc: (nom: string) => (nom === 'AJOUTEE' ? {} : undefined) };
  return { excel, win: { AscCommonExcel: excel, Asc: { editor: { wb: { customFunctionEngine } } } } };
}

describe('fonction inconnue', () => {
  it('se calcule pendant une annulation, une fonction ajoutée par une extension non', () => {
    const { win, excel } = moteur();
    expect(installerFonctionsInconnues(win) && installerFonctionsInconnues(win)).toBe(true);
    for (const verrou of [true, false]) {
      excel.g_LockCustomFunctionRecalculate = verrou;
      const rendues = ['TOTO', null, 'AJOUTEE'].map((nom) => new excel.parserFormula(nom).calculate());
      expect(rendues).toEqual(['#NAME?', '#NAME?', verrou ? undefined : '#NAME?']);
      expect(excel.g_LockCustomFunctionRecalculate).toBe(verrou);
    }
  });

  it('rend le verrou même quand le calcul échoue', () => {
    const { win, excel } = moteur();
    installerFonctionsInconnues(win);
    excel.g_LockCustomFunctionRecalculate = true;
    expect(() => new excel.parserFormula('TOTO').calculate('panne')).toThrow('panne');
    expect(excel.g_LockCustomFunctionRecalculate).toBe(true);
  });

  it('ne fait rien sans le moteur, ni sans extension chargée', () => {
    expect(installerFonctionsInconnues({})).toBe(false);
    const { excel } = moteur();
    installerFonctionsInconnues({ AscCommonExcel: excel });
    excel.g_LockCustomFunctionRecalculate = true;
    expect(new excel.parserFormula('TOTO').calculate()).toBe('#NAME?');
  });
});
