// Formules récrites par un couper-coller fait ailleurs. Grolot dit lesquelles n'ont fait que suivre les cases qu'elles lisent
// (`suivies`) : elles ne sont de personne, et un geste d'ici les défait encore, pourvu que celles qu'il garde suivent aussi.

import type { Plage } from './disposition';
import { enAnglais } from './formules';
import { dAffichage } from './genres-de-gestes';
import type { Gardee, Texte } from './gestes-suivis';
import { zonesLues, type Zone } from './gestes-rejoues';

/** Formule de la case `id` de la feuille `ws`, avant et après : seules les cases qu'elle lit changent. */
export type Recrite = { id: string; ws: string; ligne: number; colonne: number; avant: string; apres: string };

/** Cases parties d'une plage vers une autre feuille ou une autre place. */
type Coupe = { de: Zone; vers: string; lignes: number; colonnes: number };

const contient = (a: Plage, b: Plage) => a.r1 <= b.r1 && b.r2 <= a.r2 && a.c1 <= b.c1 && b.c2 <= a.c2;
const seTouchent = (a: Plage, b: Plage) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
const dans = (zone: Zone, { de }: Coupe) => zone.ws === de.ws && contient(de, zone);

/** Place d'arrivée d'une plage coupée. */
const arrivee = ({ de, vers, lignes, colonnes }: Coupe): Zone => ({
  ws: vers,
  r1: de.r1 + lignes,
  r2: de.r2 + lignes,
  c1: de.c1 + colonnes,
  c2: de.c2 + colonnes,
});

/** Au-delà, des plages éparses se compareraient trop longtemps une à une. */
const COUPES_MAX = 5_000;

const parCle = (coupes: Coupe[], cle: (coupe: Coupe) => string): Coupe[][] => {
  const groupes = new Map<string, Coupe[]>();
  for (const coupe of coupes) {
    const groupe = groupes.get(cle(coupe));
    if (groupe) groupe.push(coupe);
    else groupes.set(cle(coupe), [coupe]);
  }
  return [...groupes.values()];
};

/** Réunit les plages d'un même déplacement qui se suivent, de même largeur (`r1`, `r2`) ou de même hauteur (`c1`, `c2`). */
const enBandes = (coupes: Coupe[], debut: 'r1' | 'c1', fin: 'r2' | 'c2'): Coupe[] =>
  parCle(coupes, ({ de }) => (debut === 'r1' ? `${de.c1}|${de.c2}` : `${de.r1}|${de.r2}`)).flatMap((bande) => {
    const reunies: Coupe[] = [];
    for (const coupe of bande.sort((a, b) => a.de[debut] - b.de[debut])) {
      const derniere = reunies.at(-1);
      if (!derniere || coupe.de[debut] > derniere.de[fin] + 1) reunies.push({ ...coupe, de: { ...coupe.de } });
      else derniere.de[fin] = Math.max(derniere.de[fin], coupe.de[fin]);
    }
    return reunies;
  });

/** Un bloc coupé que des formules lisent case par case redevient une plage. */
const reunir = (coupes: Coupe[]): Coupe[] =>
  parCle(coupes, ({ de, vers, lignes, colonnes }) => [de.ws, vers, lignes, colonnes].join('|')).flatMap((parties) =>
    enBandes(enBandes(parties, 'r1', 'r2'), 'c1', 'c2'),
  );

/** Ce que ces formules disent des cases coupées, dans l'ordre où le rejouer ; null quand elles ne s'accordent pas. */
function coupesDe(win: any, recrites: Recrite[]): Coupe[] | null {
  const lues: Coupe[] = [];
  if (new Set(recrites.map(({ id }) => id)).size < recrites.length) return null;
  for (const { ws, avant, apres } of recrites) {
    const [anciennes, nouvelles] = [avant, apres].map((formule) => zonesLues(win, ws, formule));
    if (anciennes.length !== nouvelles.length) return null;
    for (const [rang, de] of anciennes.entries()) {
      const la = nouvelles[rang];
      const coupe = { de, vers: la.ws, lignes: la.r1 - de.r1, colonnes: la.c1 - de.c1 };
      const places = arrivee(coupe);
      if (places.r2 !== la.r2 || places.c2 !== la.c2) return null;
      lues.push(coupe);
    }
  }
  const coupes = reunir(lues);
  if (coupes.length > COUPES_MAX) return null;
  const memeSens = (a: Coupe, b: Coupe) => a.vers === b.vers && a.lignes === b.lignes && a.colonnes === b.colonnes;
  const seContredisent = (a: Coupe, b: Coupe) => a.de.ws === b.de.ws && seTouchent(a.de, b.de) && !memeSens(a, b);
  if (coupes.some((une, rang) => coupes.some((autre, suivant) => suivant > rang && seContredisent(une, autre))))
    return null;
  // Une plage part avant qu'une autre ne prenne sa place : dans un même déplacement, la plus avancée d'abord.
  const avance = ({ de, lignes, colonnes }: Coupe) => de.r1 * lignes + de.c1 * colonnes;
  const parties = coupes
    .filter(({ de, vers, lignes, colonnes }) => vers !== de.ws || lignes || colonnes)
    .sort((a, b) => avance(b) - avance(a));
  const ordre: Coupe[] = [];
  for (let restantes = parties; restantes.length;) {
    const libre = restantes.find((une) =>
      restantes.every((autre) => autre === une || autre.de.ws !== une.vers || !seTouchent(arrivee(une), autre.de)),
    );
    if (!libre) return null;
    ordre.push(libre);
    restantes = restantes.filter((autre) => autre !== libre);
  }
  return ordre;
}

/**
 * Fait suivre aux formules que gardent ces gestes, et à celles gardées avec eux (`gardees`), les cases coupées ailleurs ;
 * rend les cases dont un geste ne peut pas suivre. `ecrite` : cette case a-t-elle été écrite par la même demande ? Lue seule,
 * sans qu'une formule dise où elle est partie, rien ne dit si elle a changé ou si elle a bougé.
 */
export function suivreLesCoupes(
  win: any,
  gestes: readonly any[],
  gardees: Gardee[],
  recrites: Recrite[],
  ecrite: (ws: string, ligne: number, colonne: number) => boolean,
): Set<string> {
  const toutes = new Set(recrites.map(({ id }) => id));
  const { AscCommonExcel: moteur, AscCommon } = win;
  const affichage = dAffichage(win);
  const items = gestes.flatMap(({ Items }) => Items as any[]).filter((item) => item.Class && !affichage(item));
  // Une place d'avant un déplacement d'ici n'est plus celle de l'écran.
  if (items.some(({ Class: classe }) => classe !== moteur.g_oUndoRedoCell)) return toutes;
  const coupes = coupesDe(win, recrites);
  if (!coupes) return toutes;
  const toutEcrite = ({ ws, r1, r2, c1, c2 }: Zone) => {
    for (let ligne = r1; ligne <= r2; ligne += 1)
      for (let colonne = c1; colonne <= c2; colonne += 1) if (!ecrite(ws, ligne, colonne)) return false;
    return true;
  };
  const vues = new Map<Texte, boolean>();
  /** Faux quand la formule reste telle quelle sans qu'on sache si elle lit toujours les mêmes cases. */
  const suivre = (texte: Texte | null | undefined, ws: string): boolean => {
    if (!texte?.formula) return true;
    const vue = vues.get(texte);
    if (vue !== undefined) return vue;
    const lues = zonesLues(win, ws, texte.formula);
    const sure = lues.every((zone) => coupes.some((coupe) => dans(zone, coupe)) || !toutEcrite(zone));
    vues.set(texte, sure);
    const siennes = sure ? coupes.filter((coupe) => lues.some((zone) => dans(zone, coupe))) : [];
    if (!siennes.length) return sure;
    const feuille = win.Asc.editor.wbModel.getWorksheetById(ws);
    const formule = feuille && new moteur.parserFormula(texte.formula, null, feuille);
    if (!formule?.parse(false, false, new moteur.ParseResult())) return !vues.set(texte, false);
    for (const { de, vers, lignes, colonnes } of siennes) {
      const plage = new win.Asc.Range(de.c1, de.r1, de.c2, de.r2);
      formule.shiftCells(AscCommon.c_oNotifyType.Move, de.ws, plage, new AscCommon.CellBase(lignes, colonnes), vers);
    }
    texte.formula = formule.assemble(true);
    return true;
  };
  return enAnglais(win, () => {
    for (const { ws, texte } of gardees) suivre(texte, ws);
    const perdues = new Set<string>();
    const parPlace = new Map(recrites.map(({ ws, id, ligne, colonne }) => [`${ws}|${ligne}|${colonne}`, id]));
    for (const { SheetId, Data: donnees } of items) {
      const ws = String(SheetId);
      const suivies = [donnees?.oOldVal, donnees?.oNewVal].flatMap((contenu) => [contenu, contenu?.value]);
      const case_ = parPlace.get(`${ws}|${donnees?.nRow}|${donnees?.nCol}`);
      for (const texte of suivies) if (!suivre(texte, ws) && case_) perdues.add(case_);
    }
    return perdues;
  });
}
