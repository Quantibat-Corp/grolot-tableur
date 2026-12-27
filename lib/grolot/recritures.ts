// Formules que l'éditeur récrit de lui-même pour qu'elles lisent toujours les mêmes cases : lignes, colonnes ou cellules
// déplacées, couper-coller, feuille ou nom renommés, et l'annulation de tout cela. Le moteur les range à part dans son
// historique : ce que l'utilisateur tape n'y passe pas.

import { cleDeFormule } from './formules';

const MARQUE = Symbol.for('grolot.recritures');

type Noter = (wsId: string, avant?: string, apres?: string) => void;

export class Recritures {
  private relevees: [wsId: string, avant: string, apres: string][] = [];
  private suites: Map<string, Set<string>> | null = null;

  get vides(): boolean {
    return !this.relevees.length;
  }

  noter(wsId: string, avant?: string, apres?: string): void {
    if (!avant || !apres || avant === apres) return;
    this.relevees.push([wsId, avant, apres]);
    this.suites = null;
  }

  /** L'éditeur a-t-il fait de la formule `avant` de cette feuille, en une ou plusieurs fois, la formule `apres` ? */
  menent(wsId: string, avant: string, apres: string): boolean {
    const suites = (this.suites ??= this.relier());
    const [depart, arrivee] = [avant, apres].map((formule) => cle(wsId, formule));
    const [vues, aSuivre] = [new Set<string>(), [depart]];
    for (const formule of aSuivre)
      for (const suivante of suites.get(formule) ?? []) {
        if (suivante === arrivee) return true;
        if (!vues.has(suivante)) aSuivre.push(suivante);
        vues.add(suivante);
      }
    return false;
  }

  private relier(): Map<string, Set<string>> {
    const suites = new Map<string, Set<string>>();
    for (const [wsId, avant, apres] of this.relevees) {
      const depart = cle(wsId, avant);
      suites.set(depart, (suites.get(depart) ?? new Set()).add(cle(wsId, apres)));
    }
    return suites;
  }
}

const cle = (wsId: string, formule: string) => `${wsId}|${cleDeFormule(formule.replace(/^=/, ''))}`;

/** Relève chaque formule que le moteur chargé dans `win` récrit, à l'aller comme à l'annulation. */
export function ecouterRecritures(win: any, noter: Noter): void {
  const { History: historique } = win.AscCommon;
  const cellules = win.AscCommonExcel.UndoRedoCell?.prototype;
  if (!cellules?.UndoRedo || historique[MARQUE]) return;
  const RECRITE = win.AscCH.historyitem_Cell_ChangeValueUndo;
  const { Add: ajouter } = historique;
  const { UndoRedo: rejouer } = cellules;
  historique.Add = function (
    this: any,
    classe: any,
    type: number,
    wsId: unknown,
    plage: any,
    donnees: any,
    ...reste: any[]
  ) {
    if (classe === win.AscCommonExcel.g_oUndoRedoCell && type === RECRITE)
      noter(String(wsId), donnees?.oOldVal?.formula, donnees?.oNewVal?.formula);
    return ajouter.call(this, classe, type, wsId, plage, donnees, ...reste);
  };
  cellules.UndoRedo = function (
    this: any,
    type: number,
    donnees: any,
    wsId: unknown,
    annuler: boolean,
    ...reste: any[]
  ) {
    if (type === RECRITE) {
      const [avant, apres] = [donnees?.oOldVal?.formula, donnees?.oNewVal?.formula];
      noter(String(wsId), ...((annuler ? [apres, avant] : [avant, apres]) as [string?, string?]));
    }
    return rejouer.call(this, type, donnees, wsId, annuler, ...reste);
  };
  historique[MARQUE] = true;
}
