// Formules récrites par un couper-coller fait ailleurs. Grolot dit lesquelles n'ont fait que suivre les cases qu'elles lisent
// (`suivies`) : elles ne sont de personne, et un geste d'ici les défait encore, pourvu que celles qu'il garde suivent aussi.
// Un geste retient ses formules telles qu'elles étaient à son moment : les cases qu'elles lisent se cherchent à l'écran en
// rejouant ce que les gestes d'après ont déplacé, et leur nouvelle place revient au même moment.

import type { Plage } from './disposition';
import { enAnglais } from './formules';
import { dAffichage } from './genres-de-gestes';
import { texteDEtendue, type Gardee, type Texte } from './gestes-suivis';
import { zonesLues, type Zone } from './gestes-rejoues';
import { Pile, type Item, type Place } from './pile-des-gestes';

/** Formule de la case `id` de la feuille `ws`, avant et après : seules les cases qu'elle lit changent. */
export type Recrite = { id: string; ws: string; ligne: number; colonne: number; avant: string; apres: string };

/** Cases parties d'une plage vers une autre feuille ou une autre place. */
type Coupe = { de: Zone; vers: string; lignes: number; colonnes: number };

const contient = (a: Zone, b: Zone) => a.ws === b.ws && a.r1 <= b.r1 && b.r2 <= a.r2 && a.c1 <= b.c1 && b.c2 <= a.c2;
const memePlace = (a: Zone, b: Zone) => contient(a, b) && contient(b, a);
const memeTaille = (a: Plage, b: Plage) => a.r2 - a.r1 === b.r2 - b.r1 && a.c2 - a.c1 === b.c2 - b.c1;

/** Place d'arrivée d'une plage coupée. */
const arrivee = ({ r1, r2, c1, c2 }: Plage, { vers, lignes, colonnes }: Coupe): Zone => ({
  ws: vers,
  lue: true,
  r1: r1 + lignes,
  r2: r2 + lignes,
  c1: c1 + colonnes,
  c2: c2 + colonnes,
});

/** Au-delà de tant de largeurs différentes, chercher une plage prendrait trop longtemps. */
const COLONNES_MAX = 1_000;

const parCle = <T>(elements: Iterable<T>, cle: (element: T) => string): T[][] => {
  const groupes = new Map<string, T[]>();
  for (const element of elements) {
    const groupe = groupes.get(cle(element));
    if (groupe) groupe.push(element);
    else groupes.set(cle(element), [element]);
  }
  return [...groupes.values()];
};

/** Rang de la première de ces plages, rangées de haut en bas, qui commence à cette ligne ou plus bas. */
const premiereDepuis = (plages: readonly Plage[], ligne: number): number => {
  let [debut, fin] = [0, plages.length];
  while (debut < fin) {
    const milieu = (debut + fin) >> 1;
    if (plages[milieu].r1 < ligne) debut = milieu + 1;
    else fin = milieu;
  }
  return debut;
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

/** Cases parties ensemble de mêmes colonnes : leurs plages, disjointes, de haut en bas. */
type Bande = { coupe: Coupe; plages: Zone[] };

/** Un bloc coupé que des formules lisent case par case redevient une plage. */
const reunir = (coupes: Coupe[]): Bande[] =>
  parCle(coupes, ({ de, vers, lignes, colonnes }) => [de.ws, vers, lignes, colonnes].join('|')).flatMap((parties) => {
    const blocs = enBandes(enBandes(enBandes(parties, 'r1', 'r2'), 'c1', 'c2'), 'r1', 'r2');
    return parCle(blocs, ({ de }) => `${de.c1}|${de.c2}`).map((bande) => ({
      coupe: bande[0],
      plages: bande.map(({ de }) => de),
    }));
  });

/** La plage qui contient cette zone est la dernière à commencer au-dessus d'elle. */
const emporte = ({ plages }: Bande, zone: Zone): boolean => {
  const plage = plages[premiereDepuis(plages, zone.r1 + 1) - 1];
  return Boolean(plage) && contient(plage, zone);
};

/** Ce que des formules récrites disent des cases de l'éditeur : parties ensemble (`bandes`), ou restées (`restees`). */
type Dites = { bandes: Bande[]; restees: Zone[][] };

/** Null quand une de ces formules ne dit pas où sont parties ses cases, ou qu'il y en a trop. `changee` : reçue autrement ? */
function lireLesCoupes(win: any, recrites: readonly Recrite[], changee: (zone: Zone) => boolean): Dites | null {
  // Une même formule récrite plusieurs fois : d'où ses cases sont parties la première, où elles sont après la dernière.
  const parCase = new Map<string, Recrite>();
  for (const recrite of recrites) {
    const premiere = parCase.get(recrite.id);
    parCase.set(recrite.id, premiere ? { ...recrite, avant: premiere.avant } : recrite);
  }
  const lues: Coupe[] = [];
  const restees = new Map<string, Zone>();
  for (const { ws, avant, apres } of parCase.values()) {
    const [anciennes, nouvelles] = [avant, apres].map((formule) => zonesLues(win, ws, formule));
    if (anciennes.length !== nouvelles.length) return null;
    for (const [rang, de] of anciennes.entries()) {
      const la = nouvelles[rang];
      if (!memeTaille(de, la)) return null;
      if (memePlace(de, la)) restees.set(`${de.ws}|${de.r1}|${de.c1}|${de.r2}|${de.c2}`, de);
      else lues.push({ de, vers: la.ws, lignes: la.r1 - de.r1, colonnes: la.c1 - de.c1 });
    }
  }
  const bandes = reunir(lues);
  if (bandes.length > COLONNES_MAX) return null;
  // Les autres ne départagent rien : leurs cases n'ont pas changé.
  const utiles = [...restees.values()].filter((zone) => changee(zone) || bandes.some((bande) => emporte(bande, zone)));
  const colonnes = parCle(utiles, ({ ws, c1, c2 }) => `${ws}|${c1}|${c2}`);
  for (const plages of colonnes) plages.sort((a, b) => a.r1 - b.r1);
  return colonnes.length > COLONNES_MAX ? null : { bandes, restees: colonnes };
}

/** Où sont maintenant les cases d'une plage de l'écran ; null quand rien ne le dit. */
function chercher(zone: Zone, { bandes, restees }: Dites, changee: (zone: Zone) => boolean): Zone | null {
  // L'éditeur ne déplace une plage qu'avec toutes ses cases : une partie restée, elle est restée.
  const enPartieRestee = restees.some((plages) => {
    for (let rang = premiereDepuis(plages, zone.r1); rang < plages.length && plages[rang].r1 <= zone.r2; rang += 1)
      if (contient(zone, plages[rang])) return true;
    return false;
  });
  if (enPartieRestee) return zone;
  const parties = bandes.filter((bande) => emporte(bande, zone));
  const [premiere, ...autres] = parties.map(({ coupe }) => arrivee(zone, coupe));
  if (premiere) return autres.every((autre) => memePlace(premiere, autre)) ? premiere : null;
  return changee(zone) ? null : zone;
}

/** Formules gardées par des gestes, chacune mise à jour une fois. */
class FormulesSuivies {
  private readonly cibles = new Map<string, Zone | null>();
  private readonly vues = new Map<object, boolean>();
  private readonly references: ReadonlySet<unknown>;

  constructor(
    private readonly win: any,
    private readonly pile: Pile,
    private readonly dites: Dites | null,
    private readonly changee: (zone: Zone) => boolean,
  ) {
    const { cell, cellsRange, cell3D, cellsRange3D } = win.AscCommonExcel.cElementType;
    this.references = new Set([cell, cellsRange, cell3D, cellsRange3D]);
  }

  /** Où une plage lue à ce moment est partie ; elle-même si elle n'a pas bougé, null si rien ne le dit. */
  private cible(zone: Zone, moment: number): Zone | null {
    const cle = [moment, zone.ws, zone.r1, zone.c1, zone.r2, zone.c2].join('|');
    let cible = this.cibles.get(cle);
    if (cible === undefined) {
      const montree = zone.ws ? this.pile.aller(zone, moment) : null;
      const la = montree && this.dites && chercher(montree, this.dites, this.changee);
      // Emportée ici depuis, personne n'a pu la couper ailleurs.
      cible = !zone.ws ? null : !montree || la === montree ? zone : la && this.pile.retour(la, moment);
      if (cible && !memeTaille(cible, zone)) cible = null;
      this.cibles.set(cle, cible);
    }
    return cible;
  }

  /** Faux quand la formule reste telle quelle sans qu'on sache si elle lit toujours les mêmes cases. */
  suivre(texte: Texte | null | undefined, ws: string, moment: number, cle: object | null | undefined = texte): boolean {
    if (!texte?.formula || !cle) return true;
    let sure = this.vues.get(cle);
    if (sure === undefined) this.vues.set(cle, (sure = this.recrire(texte, ws, moment)));
    return sure;
  }

  suivreLeContenu(contenu: (Texte & { value?: Texte }) | null | undefined, ws: string, moment: number): boolean {
    return this.suivre(contenu, ws, moment) && this.suivre(contenu?.value, ws, moment);
  }

  private recrire(texte: Texte, ws: string, moment: number): boolean {
    const { win, pile } = this;
    const lues = zonesLues(win, ws, texte.formula!, (nom) => pile.feuille(nom, moment) ?? '');
    const cibles = lues.map((zone) => this.cible(zone, moment));
    if (cibles.includes(null)) return false;
    if (cibles.every((cible, rang) => cible === lues[rang])) return true;
    // Le moteur ne relit un nom de feuille que s'il est celui de l'écran.
    const renommee = [...lues, ...(cibles as Zone[])].some((zone) => pile.renommee(zone.ws, moment));
    const { AscCommonExcel: moteur, AscCommon, Asc } = win;
    const feuille = Asc.editor.wbModel.getWorksheetById(ws);
    const formule = !renommee && feuille && new moteur.parserFormula(texte.formula, null, feuille);
    if (!formule || !formule.parse(false, false, new moteur.ParseResult())) return false;
    const { outStack: elements } = formule;
    // Une référence à la fois : une plage arrivée où une autre était ne repart pas avec elle.
    elements.forEach((element: any, rang: number) => {
      if (!this.references.has(element.type) || element.externalLink || !element.isValid()) return;
      if (element.type === moteur.cElementType.cellsRange3D && !element.isSingleSheet()) return;
      const { r1, r2, c1, c2 } = element.getBBox0();
      const zone: Zone = { ws: String((element.wsFrom ?? element.ws).getId()), lue: true, r1, r2, c1, c2 };
      const cible = this.cible(zone, moment);
      if (!cible || cible === zone) return;
      formule.outStack = [element];
      const [plage, pas] = [new Asc.Range(c1, r1, c2, r2), new AscCommon.CellBase(cible.r1 - r1, cible.c1 - c1)];
      formule.shiftCells(AscCommon.c_oNotifyType.Move, zone.ws, plage, pas, cible.ws);
      elements[rang] = formule.outStack[0];
    });
    formule.outStack = elements;
    texte.formula = formule.assemble(true);
    return true;
  }
}

/**
 * Fait suivre aux formules que gardent ces gestes, et à celles gardées avec eux (`gardees`), les cases coupées ailleurs ;
 * rend les cases dont un geste ne peut pas suivre, telles qu'elles sont à l'écran. Null quand rien ne permet de garder ces
 * gestes. `index` : rang du dernier geste fait. `recrites` : null quand la demande a aussi déplacé leurs places. `ecrite` :
 * cette case de l'écran a-t-elle été écrite par la même demande ? Lue seule, sans qu'une formule dise où elle est partie,
 * rien ne dit si elle a changé ou si elle a bougé.
 */
export function suivreLesCoupes(
  win: any,
  gestes: readonly any[],
  index: number,
  gardees: readonly Gardee[],
  recrites: readonly Recrite[] | null,
  ecrite: (ws: string, ligne: number, colonne: number) => boolean,
): Place[] | null {
  const changee = ({ ws, r1, r2, c1, c2 }: Zone) => {
    for (let ligne = r1; ligne <= r2; ligne += 1)
      for (let colonne = c1; colonne <= c2; colonne += 1) if (!ecrite(ws, ligne, colonne)) return false;
    return true;
  };
  return enAnglais(win, () => {
    const dites = recrites && lireLesCoupes(win, recrites, changee);
    if (dites && !dites.bandes.length) return [];
    const { AscCH: types, AscCommonExcel: moteur } = win;
    const affichage = dAffichage(win);
    const debuts = [0];
    const items: Item[] = [];
    const fins: number[] = [];
    for (const { Items } of gestes) {
      for (const item of Items as Item[]) if (item.Class && !affichage(item)) items.push(item);
      while (fins.length < items.length) fins.push(items.length);
      debuts.push(items.length);
    }
    // Une feuille retirée ici reviendrait avec ses formules d'avant, et un nom défini n'est pas relu.
    const illisibles = ['SheetRemove', 'DefinedNamesChange', 'DefinedNamesChangeUndo'].map(
      (nom) => types[`historyitem_Workbook_${nom}`],
    );
    if (items.some(({ Class, Type }) => Class === moteur.g_oUndoRedoWorkbook && illisibles.includes(Type))) return null;
    const pile = new Pile(win, items, debuts[index + 1]);
    const suite = new FormulesSuivies(win, pile, dites, changee);
    // Refaire un geste ne relit pas la formule que le moteur y a récrite : il la récrit de nouveau.
    const jamaisRelue = ({ Class, Type }: Item) =>
      Class === moteur.g_oUndoRedoCell && Type === types.historyitem_Cell_ChangeValueUndo;
    const recouvertes = pile.recouvertes(fins);
    for (const { ws, texte, geste } of gardees) {
      const rang = gestes.indexOf(geste);
      if (rang >= 0 && !suite.suivre(texte, ws, debuts[rang])) return null;
    }
    const perdues = new Map<string, Place>();
    for (const [rang, item] of items.entries()) {
      const { Class: classe, SheetId, Data: donnees } = item;
      const ws = String(SheetId);
      const matrice = classe === moteur.g_oUndoRedoArrayFormula && donnees;
      const avant = matrice
        ? suite.suivre(texteDEtendue(donnees), ws, rang, donnees)
        : suite.suivreLeContenu(donnees?.oOldVal, ws, rang);
      const apres = matrice || suite.suivreLeContenu(donnees?.oNewVal, ws, pile.apres(rang, fins[rang]));
      if ((avant || recouvertes.has(rang)) && (apres || jamaisRelue(item))) continue;
      const [ligne, colonne] = matrice ? [donnees.range.r1, donnees.range.c1] : [donnees.nRow, donnees.nCol];
      const place = pile.place(ws, ligne, colonne, rang);
      if (!place) return null;
      perdues.set([place.ws, place.ligne, place.colonne].join('|'), place);
    }
    return [...perdues.values()];
  });
}
