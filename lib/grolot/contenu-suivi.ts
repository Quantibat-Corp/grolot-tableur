// Contenu gardé hors de sa case. Sa formule reste branchée sur le moteur, qui la récrit comme celles des cases quand ce
// qu'elle lit bouge : lignes, colonnes ou cases déplacées, feuille renommée, à l'aller comme à l'annulation.

import type { CelluleLue } from './editeur';
import { enAnglais } from './formules';
import type { Texte } from './gestes-suivis';

export class ContenuSuivi {
  private formule: any = null;
  private texte: string | undefined;
  /** Texte d'avant chaque geste qui l'a récrit : une référence perdue ne se retrouve pas en le défaisant. */
  private avant = new Map<object, Texte>();

  constructor(
    private win: any,
    readonly wsId: string,
    private contenu: CelluleLue,
  ) {
    this.brancher(contenu.f);
  }

  get cellule(): CelluleLue {
    return this.texte ? { ...this.contenu, f: this.texte } : this.contenu;
  }

  /** Texte d'avant chacun de ces gestes, à tenir à jour avec eux. */
  get gardes(): { geste: object; texte: Texte }[] {
    return [...this.avant].map(([geste, texte]) => ({ geste, texte }));
  }

  /** Ces gestes viennent d'être défaits : la formule reprend le texte qu'elle avait. */
  revenir(gestes: readonly object[]): void {
    const texte = gestes.map((geste) => this.avant.get(geste)?.formula).find(Boolean);
    if (texte) this.brancher(`=${texte}`);
  }

  /** Le moteur ne la suit plus. */
  lacher(): void {
    this.formule?.removeDependencies();
    this.formule = null;
  }

  private brancher(texte: string | undefined): void {
    this.lacher();
    this.texte = texte;
    const ws = this.win.Asc.editor.wbModel.getWorksheetById(this.wsId);
    if (!texte || !ws) return;
    const { ChangeFormula } = this.win.AscCommon.c_oNotifyParentType;
    const { parserFormula: Formule, ParseResult } = this.win.AscCommonExcel;
    const parent = {
      onFormulaEvent: (type: unknown, { assemble }: { assemble?: string } = {}) => {
        if (type === ChangeFormula && assemble) this.recrire(assemble);
      },
    };
    this.formule = new Formule(texte.slice(1), parent, ws);
    enAnglais(this.win, () => this.formule.parse(false, false, new ParseResult()));
    this.formule.buildDependencies();
  }

  private recrire(formula: string): void {
    if (!this.texte || this.texte === `=${formula}`) return;
    const { Points: gestes, Index: rang } = this.win.AscCommon.History;
    const { bUndoChanges: defait, bRedoChanges: refait } = this.win.Asc.editor.wbModel;
    const geste = defait || refait ? undefined : gestes[rang];
    if (geste && !this.avant.has(geste)) this.avant.set(geste, { formula: this.texte.slice(1) });
    this.texte = `=${formula}`;
  }
}
