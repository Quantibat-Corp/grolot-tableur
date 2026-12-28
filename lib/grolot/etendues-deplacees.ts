// Couper, copier, coller, glisser autour d'une formule dynamique (FILTRE, SEQUENCE, `=A2:A4*2`), comme Google Sheets.
//
// - Couper sa première case laissait le reste de l'étendue à l'ancienne place, et rien autour de la nouvelle. Glissée avec
//   Ctrl, une copie de cette case ne s'étendait pas, et l'annuler vidait les autres cases de l'étendue d'origine.
// - Une autre de ses cases, coupée, laissait un trou et partait avec la formule ; copiée, elle la posait autour de la case
//   visée, sur ce qui était écrit au-dessus. Elle part avec sa seule valeur, et la formule garde ses cases.
// - Des cases vides collées dans son étendue y laissaient un trou.

import type { Plage } from './disposition';
import { aRecalculer, estPosee, reduire } from './etendues';

const MARQUE = Symbol.for('grolot.etendues-deplacees');
type Etendue = { tete: any; etendue: any };

/** Corrige les déplacements et les copies du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerEtenduesDeplacees(win: any): boolean {
  const feuilles = win?.Asc?.editor?.wbModel?.aWorksheets?.[0]?.constructor?.prototype;
  const cellules = win?.AscCommonExcel?.Cell?.prototype;
  const collage = win?.AscCommonExcel?.g_clipboardExcel?.pasteProcessor;
  if (!feuilles?._moveRange || !cellules?.setFormula || !collage?._readExcelBinary) return false;
  if (feuilles[MARQUE]) return true;
  feuilles[MARQUE] = true;

  const deplacer = feuilles._moveRange;
  feuilles._moveRange = function (this: any, depart: any, arrivee: any, copie: boolean, autre: any, ...suite: any[]) {
    const ou = autre || this;
    const { bUndoChanges, bRedoChanges } = this.workbook;
    const partir = () => {
      const fait = deplacer.call(this, depart, arrivee, copie, autre, ...suite);
      if (ou !== this && !copie) rattacher(ou, depart, arrivee);
      return fait;
    };
    if (bUndoChanges || bRedoChanges || (ou === this && depart.isEqual(arrivee))) return partir();
    // Celles qui partent, celles qui restent, et celles qui n'ont de cases qu'à l'arrivée.
    const partantes = entamees(this, depart, true);
    const restantes = entamees(this, depart, false);
    const couvertes = entamees(ou, arrivee, false).filter(
      ({ tete }) => ![...partantes, ...restantes].some((autre) => autre.tete === tete),
    );
    if (!partantes.length && !restantes.length && !couvertes.length) return partir();
    const { History } = win.AscCommon;
    History.Create_NewPoint();
    History.StartTransaction();
    try {
      const reduites = partantes.map(({ tete, etendue }) => reduire(win, tete, etendue));
      const laissees = restantes.map((restante) => detacher(win, depart, restante));
      const fait = partir();
      if (copie)
        for (const tete of reduites) {
          const { nRow, nCol } = tete.parent;
          for (const [ws, r, c] of [
            [this, nRow, nCol],
            [ou, nRow + arrivee.r1 - depart.r1, nCol + arrivee.c1 - depart.c1],
          ])
            ws._getCellNoEmpty(r, c, (cellule: any) => cellule?.getFormulaParsed() && cellule.setIsDirty(true));
        }
      for (const { tete, places } of laissees) {
        if (copie) for (const { r, c } of places) if (ou !== this || !arrivee.contains(c, r)) videLaCase(this, r, c);
        if (estPosee(tete)) aRecalculer(tete);
      }
      for (const { tete, etendue } of couvertes) {
        if (!estPosee(tete) || !ou.dynamicArrayManager.isAutoExpandBBox(etendue)) continue;
        aRecalculer(reduire(win, tete, etendue));
      }
      return fait;
    } finally {
      History.EndTransaction();
    }
  };

  // Une case partie n'existe plus dans sa feuille : annuler ou rétablir ne lui rendait pas l'étendue qu'elle avait reprise.
  const poser = cellules.setFormula;
  cellules.setFormula = function (this: any, texte: string, brut: any, ref: any, donnees: any) {
    poser.call(this, texte, brut, ref, donnees);
    const { bUndoChanges, bRedoChanges } = this.ws.workbook;
    if (!ref || this.getFormulaParsed() || !(bUndoChanges || bRedoChanges)) return;
    this.ws._getCellNoEmpty(ref.r1, ref.c1, (premiere: any) => {
      const formule = premiere?.getFormulaParsed();
      if (formule?.getArrayFormulaRef()?.isEqual(ref)) this.setFormulaParsed(formule, brut, donnees);
    });
  };

  // Le collage relit les cases copiées dans un classeur à part : celles que la formule remplissait sans elle la perdent.
  const relire = collage._readExcelBinary;
  collage._readExcelBinary = function (this: any, texte: string, classeur: any, feuilleEntiere: boolean) {
    const relues = relire.call(this, texte, classeur, feuilleEntiere);
    if (!feuilleEntiere && this.activeRange) garderLesValeurs(win, classeur.aWorksheets[0], this.activeRange);
    return relues;
  };
  return true;
}

/** Formules dynamiques dont cette plage a une partie de l'étendue : avec leur première case (`tete`), ou sans elle. */
function entamees(ws: any, plage: any, tete: boolean): Etendue[] {
  const trouvees = new Map<any, any>();
  chaqueCase(ws, plage, (cellule) => {
    const formule = cellule.getFormulaParsed?.();
    const etendue = formule?.getDynamicRef?.();
    if (etendue && plage.contains(etendue.c1, etendue.r1) === tete && !plage.containsRange(etendue))
      ws._getCellNoEmpty(etendue.r1, etendue.c1, (premiere: any) => {
        const portee = premiere?.getFormulaParsed();
        if (portee?.getDynamicRef()?.isEqual(etendue)) trouvees.set(portee, etendue);
      });
  });
  return [...trouvees].map(([formule, etendue]) => ({ tete: formule, etendue }));
}

/** Remplace par leur valeur les cases de cette étendue qui partent sans sa première ; rend leurs places, et la formule. */
function detacher(
  win: any,
  depart: any,
  { tete, etendue }: Etendue,
): { tete: any; places: { r: number; c: number }[] } {
  const { ws } = tete;
  const places: { r: number; c: number; valeur: any }[] = [];
  chaqueCase(ws, depart.intersection(etendue), (cellule) => {
    places.push({ r: cellule.nRow, c: cellule.nCol, valeur: cellule.getValueData().value });
  });
  const reduite = reduire(win, tete, etendue);
  const { UndoRedoData_CellValueData: Contenu } = win.AscCommonExcel;
  for (const { r, c, valeur } of places)
    ws._getCell(r, c, (cellule: any) => cellule.setValueData(new Contenu(null, valeur)));
  return { tete: reduite, places };
}

function garderLesValeurs(win: any, copiee: any, zone: string): void {
  const { executeInR1C1Mode: enA1, g_oRangeCache: plages } = win.AscCommonExcel;
  let lue: any = null;
  enA1(false, () => {
    lue = plages.getAscRange(zone);
  });
  if (!copiee || !lue) return;
  chaqueCase(copiee, lue, (cellule) => {
    const formule = cellule.getFormulaParsed?.();
    const ref = formule?.getCm?.() == null ? null : formule.getArrayFormulaRef();
    if (ref && !lue.contains(ref.c1, ref.r1)) cellule.setFormulaInternal(null, true);
  });
}

/**
 * D'une feuille à l'autre, le moteur ne pose une formule sur plusieurs cases que dans la première : les suivantes gardaient
 * celle de la feuille de départ, et les effacer puis annuler la rendait à la même place dans la feuille d'arrivée.
 */
function rattacher(ws: any, depart: Plage, arrivee: Plage): void {
  chaqueCase(ws, arrivee, (cellule) => {
    const formule = cellule.getFormulaParsed?.();
    const ref = formule?.getArrayFormulaRef?.();
    if (!ref || formule.ws === ws) return;
    ws._getCellNoEmpty(ref.r1 + arrivee.r1 - depart.r1, ref.c1 + arrivee.c1 - depart.c1, (premiere: any) => {
      const posee = premiere?.getFormulaParsed();
      if (posee?.ws === ws && posee.getArrayFormulaRef()) cellule.setFormulaParsed(posee);
    });
  });
}

const chaqueCase = (ws: any, { r1, c1, r2, c2 }: Plage, voir: (cellule: any) => void): void =>
  ws.getRange3(r1, c1, r2, c2)._foreachNoEmpty(voir);

const videLaCase = (ws: any, ligne: number, colonne: number): void =>
  ws._getCell(ligne, colonne, (cellule: any) => cellule.setValue(''));
