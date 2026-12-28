import { describe, expect, it } from 'vitest';
import { installerFichesEtendues } from '../../lib/grolot/fiches-etendues';

/** Moteur réduit : `joues` garde les types que l'annulation joue, `retirees` les fiches que le classeur retire. */
function moteur() {
  const joues: string[] = [];
  const retirees: string[] = [];
  class Workbook {
    checkRemoveMetadataByCmIndex(numero: number): unknown {
      return retirees.push(`description ${numero}`);
    }
    checkRemoveMetadataByVmIndex(numero: number): unknown {
      return retirees.push(`place ${numero}`);
    }
  }
  const noms = ['Metadata', 'RichValueData', 'RichValueStructures', 'RichValueTypesInfo', 'SheetAdd'];
  class Annulation {
    UndoRedo(type: number, _donnees: unknown, _feuille: unknown, annuler: boolean) {
      joues.push(`${noms[type]} ${annuler ? 'annulé' : 'rétabli'}`);
    }
    Undo(type: number, donnees: unknown) {
      this.UndoRedo(type, donnees, null, true);
    }
    Redo(type: number, donnees: unknown) {
      this.UndoRedo(type, donnees, null, false);
    }
  }
  const annulation = new Annulation();
  const AscCH = Object.fromEntries(noms.map((nom, type) => [`historyitem_Workbook_${nom}`, type]));
  const win: any = { AscCH, AscCommonExcel: { Workbook, g_oUndoRedoWorkbook: annulation } };
  return { win, annulation, joues, retirees, classeur: new Workbook(), type: (nom: string) => noms.indexOf(nom) };
}

describe('Fiches des formules étendues', () => {
  it('ne retire aucune fiche : la renumérotation laisserait les autres formules sans la leur', () => {
    const { win, classeur, retirees } = moteur();
    installerFichesEtendues(win);
    expect(classeur.checkRemoveMetadataByCmIndex(1)).toBeNull();
    expect(classeur.checkRemoveMetadataByVmIndex(1)).toBeNull();
    expect(retirees).toEqual([]);
  });

  it('annule et rétablit le geste sans toucher au registre', () => {
    const { win, annulation, joues, type } = moteur();
    installerFichesEtendues(win);
    for (const nom of ['Metadata', 'RichValueData', 'RichValueStructures', 'RichValueTypesInfo', 'SheetAdd']) {
      annulation.Undo(type(nom), null);
      annulation.Redo(type(nom), null);
    }
    expect(joues).toEqual(['SheetAdd annulé', 'SheetAdd rétabli']);
  });

  it('ne s’installe qu’une fois, et pas dans un moteur qui n’a pas ces fiches', () => {
    const { win, annulation } = moteur();
    expect(installerFichesEtendues(win)).toBe(true);
    const { UndoRedo } = annulation;
    expect(installerFichesEtendues(win)).toBe(true);
    expect(annulation.UndoRedo).toBe(UndoRedo);
    expect(installerFichesEtendues({ AscCommonExcel: { Workbook: class {} } })).toBe(false);
  });
});
