// Les gestes d'ici rejoués à vide : où étaient les cases et les feuilles de l'écran à chaque moment de la pile d'annulation.

import { genresDe, PAR_RANGS } from './genres-de-gestes';
import { effetDe, type Effet, type Zone } from './gestes-rejoues';

/** Élément d'un geste, tel que le moteur le garde. */
export type Item = { Class: unknown; Type: number; SheetId: unknown; Data?: any };
type Suivre = (zone: Zone, moment: number) => Zone | null;

/** Case de l'éditeur. */
export type Place = { ws: string; ligne: number; colonne: number };

/** Les gestes d'ici, élément par élément. Un moment est l'état d'avant l'élément de ce rang ; à l'écran, on est à `present`. */
export class Pile {
  private readonly effets = new Map<string, Effet | null>();
  /** Éléments qui déplacent des cases, et parmi eux ceux qui changent le rang de lignes ou de colonnes, ou des feuilles. */
  private readonly deplacants: number[];
  private readonly parRangs: number[];
  private readonly noms: { rang: number; ws: string; avant: string; apres: string }[];
  /** Feuilles par leur nom, à chaque moment demandé. */
  private readonly parMoment = new Map<number, ReadonlyMap<string, string>>();

  constructor(
    private readonly win: any,
    readonly items: readonly Item[],
    private readonly present: number,
  ) {
    const { AscCH: types, AscCommonExcel: moteur } = win;
    const desRangs = genresDe(types, PAR_RANGS);
    const rangs = [...items.keys()];
    this.deplacants = rangs.filter((rang) => this.effet(rang, true) || this.effet(rang, false));
    this.parRangs = this.deplacants.filter(
      (rang) => items[rang].Class === moteur.g_oUndoRedoWorkbook || desRangs.has(items[rang].Type),
    );
    this.noms = rangs.flatMap((rang) => {
      const { Class: classe, Type: type, SheetId: ws, Data: donnees } = items[rang];
      return classe === moteur.g_oUndoRedoWorksheet && type === types.historyitem_Worksheet_Rename
        ? [{ rang, ws: String(ws), avant: String(donnees.from), apres: String(donnees.to) }]
        : [];
    });
  }

  private effet(rang: number, annuler: boolean): Effet | null {
    const cle = `${rang}|${annuler}`;
    if (!this.effets.has(cle)) this.effets.set(cle, effetDe(this.win, this.items[rang], annuler));
    return this.effets.get(cle)!;
  }

  private parcourir(zone: Zone, de: number, a: number, deplacants: readonly number[]): Zone | null {
    const annuler = a < de;
    const entre = deplacants.filter((rang) => Math.min(a, de) <= rang && rang < Math.max(a, de));
    let suivie: Zone | null = zone;
    for (const rang of annuler ? entre.reverse() : entre) {
      const effet = this.effet(rang, annuler);
      if (suivie && effet) suivie = effet(suivie);
    }
    return suivie;
  }

  /** Une plage lue à ce moment, à l'écran, et l'inverse ; null quand un geste l'emporte. */
  aller: Suivre = (zone, moment) => this.parcourir(zone, moment, this.present, this.deplacants);
  retour: Suivre = (zone, moment) => this.parcourir(zone, this.present, moment, this.deplacants);

  /** La ligne et la colonne d'une case de ce moment, à l'écran : elles y restent quand on trie ou déplace des cases. */
  place(ws: string, ligne: number, colonne: number, moment: number): Place | null {
    const zone = { ws, r1: ligne, r2: ligne, c1: colonne, c2: colonne };
    const la = this.parcourir(zone, moment, this.present, this.parRangs);
    return la && { ws: la.ws, ligne: la.r1, colonne: la.c1 };
  }

  /** Moment où se lit la formule qu'écrit un élément : celle que le moteur récrit avant de déplacer des cases, après. */
  apres(rang: number, fin: number): number {
    const { Class: classe, Type: type } = this.items[rang];
    const { AscCH: types, AscCommonExcel: moteur } = this.win;
    if (classe !== moteur.g_oUndoRedoCell || type !== types.historyitem_Cell_ChangeValueUndo) return rang + 1;
    return (this.deplacants.find((autre) => rang < autre && autre < fin) ?? rang) + 1;
  }

  /**
   * Éléments dont le contenu d'avant ne revient pas : dans le même geste (`fins` : où finit celui de chacun), un élément
   * plus ancien écrit la même case, et la rend après lui. Ainsi le total d'une ligne supprimée, que le moteur récrit d'abord.
   */
  recouvertes(fins: readonly number[]): Set<number> {
    const { AscCH: types, AscCommonExcel: moteur } = this.win;
    const saisies = [types.historyitem_Cell_ChangeValue, types.historyitem_Cell_ChangeValueUndo];
    const deplacants = new Set(this.deplacants);
    const recouvertes = new Set<number>();
    let ecrites = new Set<string>();
    this.items.forEach(({ Class: classe, Type: type, SheetId, Data: donnees }, rang) => {
      if (fins[rang] !== fins[rang - 1] || deplacants.has(rang)) ecrites = new Set();
      if (donnees?.nRow === undefined) return;
      const place = [String(SheetId), donnees.nRow, donnees.nCol].join('|');
      if (ecrites.has(place)) recouvertes.add(rang);
      if (classe === moteur.g_oUndoRedoCell && saisies.includes(type)) ecrites.add(place);
    });
    return recouvertes;
  }

  /** Cette feuille portait-elle alors un autre nom qu'à l'écran ? */
  renommee(ws: string, moment: number): boolean {
    if (!this.noms.length) return false;
    const nom = this.win.Asc.editor.wbModel.getWorksheetById(ws)?.getName();
    return nom === undefined || this.feuille(nom, moment) !== ws;
  }

  /** Feuille qui portait ce nom à ce moment. */
  feuille(nom: string, moment: number): string | undefined {
    const connu = this.noms.length ? moment : this.present;
    let feuilles = this.parMoment.get(connu);
    if (!feuilles) {
      const noms = new Map<string, string>(
        this.win.Asc.editor.wbModel.aWorksheets.map((ws: any) => [String(ws.getId()), ws.getName()]),
      );
      for (const { rang, ws, avant } of [...this.noms].reverse())
        if (moment <= rang && rang < this.present && noms.has(ws)) noms.set(ws, avant);
      for (const { rang, ws, apres } of this.noms)
        if (this.present <= rang && rang < moment && noms.has(ws)) noms.set(ws, apres);
      feuilles = new Map([...noms].map(([ws, porte]) => [porte.toLowerCase(), ws]));
      this.parMoment.set(connu, feuilles);
    }
    return feuilles.get(nom.toLowerCase());
  }
}
