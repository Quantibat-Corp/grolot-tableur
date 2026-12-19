// Fils de Grolot dans les commentaires de l'éditeur (host:comments). L'hôte sert l'ensemble complet des fils : le
// tableur pose, met à jour ou retire les commentaires marqués de Grolot pour qu'ils le reflètent, sans historique
// d'annulation, et laisse les notes de case (`n`) telles quelles. Une case ne porte qu'un commentaire dans
// l'éditeur : un fil dont la case porte déjà une note ou un autre fil n'est pas montré.
//
// Gestes de l'utilisateur sur un fil, lus quand l'éditeur signale le changement :
//   réponse écrite : sheet:comment-reply { fil, texte } ; résolu ou rouvert : sheet:comment-resolve { fil, resolu }.
// Montrés tout de suite ; le host:comments suivant fait foi. Un texte de Grolot modifié, une réponse ou un fil
// supprimé sont remis tels que servis.

import {
  filDe,
  gestes,
  lireFils,
  memeVue,
  vueLue,
  vueVoulue,
  type Affichage,
  type Fil,
  type VueCommentaire,
} from './commentaires';

type Envoi = (type: string, payload?: Record<string, any>) => void;

/** Case de l'éditeur pour des identifiants de Grolot. */
export type CaseEditeur = { wsId: string; ligne: number; colonne: number };

export interface LocalisationCases {
  /** null : case inconnue de Grolot ou classeur non lié ; undefined : changements de structure pas encore lus. */
  localiser(feuille: string, ligne: string, colonne: string): CaseEditeur | null | undefined;
}

/** Nouvel essai quand la structure n'est pas encore lue (même cadence que l'envoi des changements). */
const REESSAI = 400;
const INSTALLE = Symbol.for('grolot.fils-commentaires');

export class FilsCommentaires {
  private servis: Fil[] = [];
  private affichages = new Map<string, Affichage>();
  /** Identifiants des commentaires de l'éditeur qui portent un fil, pour reconnaître leur suppression. */
  private poses = new Map<string, string>();
  private enCours = false;
  private minuteur: ReturnType<typeof setTimeout> | null = null;

  constructor(
    private cases: LocalisationCases,
    private fenetre: () => any,
    private envoyer: Envoi,
  ) {}

  /** Ensemble complet des fils servis par l'hôte ; ce que l'utilisateur avait fait depuis est remplacé. */
  definir(payload: unknown): void {
    this.servis = lireFils(payload);
    this.affichages.clear();
    this.reconcilier();
  }

  /** Nouveau fichier : les fils servis ne valent plus. */
  oublier(): void {
    if (this.minuteur) clearTimeout(this.minuteur);
    this.minuteur = null;
    this.servis = [];
    this.affichages.clear();
    this.poses.clear();
  }

  installer(win: any): void {
    const api = win?.Asc?.editor;
    if (!api?.asc_registerCallback || api[INSTALLE]) return;
    api[INSTALLE] = true;
    api.asc_registerCallback('asc_onChangeCommentData', (_id: string, commentaire: any) => this.change(commentaire));
    api.asc_registerCallback('asc_onRemoveComment', (id: string) => {
      if (!this.enCours && this.poses.has(String(id))) this.planifier(0);
    });
    // Un fichier enregistré ne garde pas les fils : leur marque s'y perdrait et ils reviendraient comme des notes.
    const telecharger = api.asc_DownloadAs;
    if (typeof telecharger === 'function')
      api.asc_DownloadAs = (...args: unknown[]) => this.sansFils(win, () => telecharger.apply(api, args));
  }

  /** Met les commentaires de Grolot de l'éditeur en accord avec les fils servis. */
  reconcilier(): void {
    if (this.minuteur) clearTimeout(this.minuteur);
    this.minuteur = null;
    const win = this.fenetre();
    const api = win?.Asc?.editor;
    if (!api?.wbModel || !api.wb) return;
    const cibles = new Map<string, CaseEditeur | null>();
    for (const fil of this.servis) {
      const lieu = this.cases.localiser(fil.feuille, fil.ligne, fil.colonne);
      if (lieu === undefined) return this.planifier(REESSAI);
      cibles.set(fil.id, lieu);
    }
    this.sansHistorique(win, () => {
      const presents = this.presents(win);
      for (const [id, liste] of presents)
        if (!cibles.get(id)) for (const p of liste) this.retirer(win, p);
        else for (const p of liste.slice(1)) this.retirer(win, p);
      for (const fil of this.servis) {
        const lieu = cibles.get(fil.id);
        if (!lieu) continue;
        const voulue = vueVoulue(fil, this.affichages.get(fil.id));
        const present = presents.get(fil.id)?.[0];
        const memeCase =
          present &&
          String(present.ws.getId()) === lieu.wsId &&
          present.c.nRow === lieu.ligne &&
          present.c.nCol === lieu.colonne;
        if (present && memeCase) {
          if (!memeVue(vueLue(present.c), voulue)) this.changer(win, present, voulue);
          continue;
        }
        if (present) this.retirer(win, present);
        this.ajouter(win, lieu, voulue);
      }
    });
    this.poses = new Map(
      [...this.presents(win)].flatMap(([id, liste]) => liste.map((p) => [String(p.c.asc_getId()), id])),
    );
  }

  private change(commentaire: any): void {
    if (this.enCours) return;
    const id = filDe(commentaire);
    const fil = id ? this.servis.find((f) => f.id === id) : undefined;
    if (!fil) return;
    const affichage = this.affichages.get(fil.id) ?? { resolu: fil.resolu, envoyees: [] };
    const faits = gestes(commentaire, affichage);
    for (const reponse of faits.reponses) {
      this.envoyer('sheet:comment-reply', { fil: fil.id, texte: reponse.texte });
      affichage.envoyees.push(reponse);
    }
    if (faits.resolu !== null) {
      this.envoyer('sheet:comment-resolve', { fil: fil.id, resolu: faits.resolu });
      affichage.resolu = faits.resolu;
    }
    this.affichages.set(fil.id, affichage);
    // L'éditeur termine son propre changement avant que le fil soit remis comme voulu.
    this.planifier(0);
  }

  private planifier(delai: number): void {
    if (this.minuteur) clearTimeout(this.minuteur);
    this.minuteur = setTimeout(() => this.reconcilier(), delai);
  }

  /** Commentaires marqués de Grolot, par fil, avec leur feuille. */
  private presents(win: any): Map<string, { ws: any; c: any }[]> {
    const presents = new Map<string, { ws: any; c: any }[]>();
    for (const ws of win.Asc.editor.wbModel.aWorksheets ?? [])
      for (const c of ws.aComments ?? []) {
        const id = filDe(c);
        if (id) presents.set(id, [...(presents.get(id) ?? []), { ws, c }]);
      }
    return presents;
  }

  private commentateur(win: any, ws: any): any {
    return win.Asc.editor.wb?.getWorksheet?.(ws.getIndex())?.cellCommentator ?? null;
  }

  private construire(win: any, vue: VueCommentaire, ligne: number, colonne: number): any {
    const remplir = (c: any, v: { auteur: string; date: number | null; texte: string; marque: string }) => {
      c.asc_putText(v.texte);
      c.asc_putUserName(v.auteur);
      c.asc_putUserId(`grolot:${v.auteur}`);
      const ms = v.date === null ? '' : String(v.date);
      c.asc_putOnlyOfficeTime(ms);
      c.asc_putTime(ms);
      c.asc_putUserData(v.marque);
      return c;
    };
    const commentaire = remplir(new win.Asc.asc_CCommentData(), vue);
    commentaire.asc_putSolved(vue.resolu);
    commentaire.asc_putDocumentFlag(false);
    commentaire.asc_putCol(colonne);
    commentaire.asc_putRow(ligne);
    for (const r of vue.reponses) commentaire.asc_addReply(remplir(new win.Asc.asc_CCommentData(), r));
    return commentaire;
  }

  private ajouter(win: any, lieu: CaseEditeur, vue: VueCommentaire): void {
    const ws = win.Asc.editor.wbModel.getWorksheetById?.(lieu.wsId);
    const commentateur = ws && this.commentateur(win, ws);
    if (!commentateur) return;
    // La case porte déjà une note ou un autre commentaire : la note de la case l'emporte.
    if ((ws.aComments ?? []).some((c: any) => c.nRow === lieu.ligne && c.nCol === lieu.colonne)) return;
    commentateur.addComment(this.construire(win, vue, lieu.ligne, lieu.colonne), true);
  }

  private changer(win: any, present: { ws: any; c: any }, vue: VueCommentaire): void {
    const commentateur = this.commentateur(win, present.ws);
    commentateur?.changeComment(
      present.c.asc_getId(),
      this.construire(win, vue, present.c.nRow, present.c.nCol),
      false,
      false,
      true,
    );
  }

  private retirer(win: any, present: { ws: any; c: any }): void {
    this.commentateur(win, present.ws)?.removeComment(present.c.asc_getId(), false, true, false);
  }

  /** `fn` voit les feuilles sans les fils de Grolot ; ils sont rendus ensuite, sans passer par l'éditeur. */
  private sansFils<T>(win: any, fn: () => T): T {
    const gardes = new Map<any, any[]>();
    for (const ws of win.Asc.editor.wbModel?.aWorksheets ?? []) {
      if (!(ws.aComments ?? []).some(filDe)) continue;
      gardes.set(ws, ws.aComments);
      ws.aComments = ws.aComments.filter((c: any) => !filDe(c));
    }
    try {
      return fn();
    } finally {
      for (const [ws, commentaires] of gardes) ws.aComments = commentaires;
    }
  }

  /** Les fils viennent de Grolot : ni annulables, ni comptés comme une modification du classeur. */
  private sansHistorique(win: any, fn: () => void): void {
    const historique = win.AscCommon?.History;
    this.enCours = true;
    historique?.TurnOff?.();
    try {
      fn();
    } finally {
      historique?.TurnOn?.();
      this.enCours = false;
    }
  }
}
