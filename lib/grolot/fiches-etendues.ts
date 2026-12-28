// Fiches des formules étendues. Le moteur les garde dans un registre commun à tout le classeur, et chaque formule n'en connaît
// que le numéro : ce qu'elle est (dynamique), et la place qu'il lui faudrait quand une case la gêne.
//
// Il en retirait une dès qu'elle ne servait plus, en renumérotant les suivantes, et rendait à chaque Ctrl+Z le registre d'avant
// le geste. Les formules reçues entre-temps, ou reposées par le calcul, gardaient un numéro qui n'existait plus : dessiner la
// sélection échouait, et avec elle la saisie en cours (jamais enregistrée) ou l'envoi reçu (classeur à rouvrir).
//
// Le registre ne fait donc que grandir : un numéro donné vaut pour toute la séance. Une même place est réécrite sous la même
// fiche, il reste petit ; il n'est jamais enregistré en base.

const MARQUE = Symbol.for('grolot.fiches-etendues');
const REGISTRE = ['Metadata', 'RichValueData', 'RichValueStructures', 'RichValueTypesInfo'];

/** Garde les fiches du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerFichesEtendues(win: any): boolean {
  const classeur = win?.AscCommonExcel?.Workbook?.prototype;
  const annulation = win?.AscCommonExcel?.g_oUndoRedoWorkbook;
  if (!classeur?.checkRemoveMetadataByCmIndex || !classeur.checkRemoveMetadataByVmIndex || !annulation?.UndoRedo)
    return false;
  if (classeur[MARQUE]) return true;
  classeur.checkRemoveMetadataByCmIndex = () => null;
  classeur.checkRemoveMetadataByVmIndex = () => null;
  const gardes = new Set(REGISTRE.map((nom) => win.AscCH[`historyitem_Workbook_${nom}`]));
  const jouer = annulation.UndoRedo;
  annulation.UndoRedo = function (this: any, type: number, ...reste: unknown[]) {
    return gardes.has(type) ? undefined : jouer.call(this, type, ...reste);
  };
  classeur[MARQUE] = true;
  return true;
}
