import { describe, expect, it, vi } from 'vitest';
import {
  garderEspaces,
  installerFormulesPartagees,
  installerFormulesPartageesDesQuePret,
} from '../../lib/grolot/formules-partagees';

describe('garderEspaces', () => {
  it('reprend les espaces de la formule d’origine dans la formule décalée', () => {
    expect(garderEspaces('TEXT(C30, B30)', 'TEXT(C30,B30)', 'TEXT(C94,B94)')).toBe('TEXT(C94, B94)');
    expect(garderEspaces('SUM( $A$1:A30 ) * 2', 'SUM($A$1:A30)*2', 'SUM($A$1:A94)*2')).toBe('SUM( $A$1:A94 ) * 2');
  });

  it('garde les chaînes et les noms de feuille tels quels', () => {
    expect(
      garderEspaces(
        'IF(A3 = "a, b", \'Feuil 1\'!B3, "")',
        'IF(A3="a, b",\'Feuil 1\'!B3,"")',
        'IF(A70="a, b",\'Feuil 1\'!B70,"")',
      ),
    ).toBe('IF(A70 = "a, b", \'Feuil 1\'!B70, "")');
  });

  it('laisse la formule du moteur quand les écritures diffèrent par autre chose que les références', () => {
    expect(garderEspaces('text(C30, B30)', 'TEXT(C30,B30)', 'TEXT(C94,B94)')).toBeNull();
    expect(garderEspaces('A30 + B30', 'A30+B30', 'A94-B94')).toBeNull();
    expect(garderEspaces('A30 + B30', 'A30+B30', 'A94+B94+1')).toBeNull();
    expect(garderEspaces('"ouvert', '"ouvert', '"ouvert')).toBeNull();
  });

  it('ne change rien sans espace à rendre', () => {
    expect(garderEspaces('A30+B30', 'A30+B30', 'A94+B94')).toBeNull();
  });
});

describe('installerFormulesPartagees', () => {
  const moteur = (formule: string) => {
    const PrepareFormulaToWrite = vi.fn(() => ({ formula: formule, ref: {}, si: 0 }));
    const win = { AscCommonExcel: { InitSaveManager: function () {} as any } };
    win.AscCommonExcel.InitSaveManager.prototype.PrepareFormulaToWrite = PrepareFormulaToWrite;
    return win;
  };
  const cellule = (nRow: number) => ({
    nRow,
    nCol: 2,
    getFormulaParsed: () => ({
      getShared: () => ({ base: { nRow: 29, nCol: 2 } }),
      getFormulaRaw: () => 'TEXT(C30, B30)',
      assemble: () => 'TEXT(C30,B30)',
    }),
  });

  it('écrit le premier bloc décalé avec les espaces d’origine, une seule fois installé', () => {
    const win = moteur('TEXT(C94,B94)');
    expect(installerFormulesPartagees(win)).toBe(true);
    expect(installerFormulesPartagees(win)).toBe(true);
    const ecrivain = new win.AscCommonExcel.InitSaveManager();
    expect(ecrivain.PrepareFormulaToWrite(cellule(93)).formula).toBe('TEXT(C94, B94)');
  });

  it('ne touche pas la cellule d’origine ni un moteur sans écrivain', () => {
    const win = moteur('TEXT(C30, B30)');
    installerFormulesPartagees(win);
    expect(new win.AscCommonExcel.InitSaveManager().PrepareFormulaToWrite(cellule(29)).formula).toBe('TEXT(C30, B30)');
    expect(installerFormulesPartagees({})).toBe(false);
  });
});

describe('installerFormulesPartageesDesQuePret', () => {
  it('attend que le moteur ait chargé son écrivain', () => {
    vi.useFakeTimers();
    const win: any = {};
    installerFormulesPartageesDesQuePret(() => win, 10, 200);
    const PrepareFormulaToWrite = () => ({});
    win.AscCommonExcel = { InitSaveManager: function () {} };
    win.AscCommonExcel.InitSaveManager.prototype.PrepareFormulaToWrite = PrepareFormulaToWrite;
    vi.advanceTimersByTime(250);
    expect(win.AscCommonExcel.InitSaveManager.prototype.PrepareFormulaToWrite).not.toBe(PrepareFormulaToWrite);
    vi.useRealTimers();
  });
});
