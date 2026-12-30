// Pont Grolot : le classeur ouvert dans l'éditeur tenu en phase avec le classeur enregistré par Grolot.
//
// Messages reçus de la page hôte (même contrôle d'origine que l'API d'intégration) :
//   sheet:snapshot -> sheet:snapshot-ready { feuilles } : contenu du fichier ouvert, pour créer le classeur ;
//   sheet:bind { instantane } -> sheet:bound : aligne le fichier ouvert sur le classeur enregistré ;
//   sheet:apply { operations } -> sheet:applied : opérations venues de Grolot (synchronisation, refus, journal) ;
//     attend qu'aucune case ne soit en cours de saisie, ni aucune fenêtre ouverte s'il ajoute, range ou retire des
//     feuilles, des lignes ou des colonnes ; en lecture aussi, comme sheet:bind (`writesReadOnly`) ;
//     sheet:error si l'éditeur en a perdu, même une case, si l'une est d'un type inconnu (version plus récente de Grolot)
//     ou sans classeur lié : à la page de rouvrir la feuille. Une ligne, une colonne ou une feuille que la copie n'a plus
//     vient d'être retirée ici : ce qui la vise est laissé de côté, et le retrait part à Grolot ;
//     `apres`, sur des lignes ou des colonnes insérées : celles qui les précédaient chez Grolot, la plus proche en dernier ;
//     `voisine_saisie` : celle qui les précédait à l'écran d'où elles viennent ;
//     `ordres`, sur des cases à formules : l'ordre des lignes et des colonnes pour lequel ces formules sont écrites, quand
//     celui de l'écran en diffère (une ligne retirée ici n'est pas encore enregistrée) ;
//   sheet:flush { attendre?, refermer? } -> sheet:flushed : envoie tout de suite les changements en attente ; `attendre` :
//     une fois la case en cours de saisie refermée ; `refermer` : la valide d'abord, parce qu'on quitte l'écran ;
//   sheet:activate { feuille } -> sheet:activated : affiche une feuille enregistrée ;
//   sheet:dim { feuilles } -> sheet:dimmed : grise le nom de ces feuilles dans la barre des onglets ;
//   sheet:select { feuille, lignes, colonne? } -> sheet:selected { lignes, colonne } ou
//     sheet:select:error { message } : ouvre la feuille enregistrée et sélectionne ces lignes entières, ou leur case
//     de la colonne `colonne` si la feuille la connaît (`colonne` rendue, null sinon), sans rien écrire.
// Messages émis : sheet:changes { operations }, à chaque lot de changements faits dans l'éditeur, et après une écriture de
//   Grolot si des formules en changent de résultat. `cellules.resultats` : ce que l'éditeur a recalculé sans saisie, que
//   Grolot enregistre sans le compter comme une saisie ni le rendre aux autres postes ; `rendues`, sur des lignes ou des
//   colonnes insérées : les identifiants qu'elles avaient avant d'être supprimées, puis rendues par Ctrl+Z ;
//   sheet:shown { feuille }, quand l'utilisateur ouvre une autre feuille enregistrée.

import { aligner, type Instantane } from './alignement';
import { AllersRetours } from './allers-retours';
import { garderCeQuiSeRetablit, renoncer } from './annulation';
import { appliquer } from './application';
import { waitForDocumentContentReady } from '../onlyoffice/open-state';
import { cadre, ecarterCasesVides, EDITEUR_OCCUPE, feuilles, lireFeuille } from './editeur';
import { identifiants, intervalles, type Contexte } from './contexte';
import { ContenusRecus, type Origine } from './contenus-recus';
import { Ecritures } from './ecritures';
import type { CaseEditeur, LocalisationCases } from './fils-commentaires';
import { deplaceLesPlaces, GestesOuverts } from './gestes-ouverts';
import type { ClasseurImport } from './import-feuilles';
import { nommerLesFeuillesCitees, renommages } from './noms';
import { Ombre, type Operation, type Role, type Structure } from './ombre';
import { rangements } from './ordre-feuilles';
import { chargerPolices } from './polices';
import { ecouterRecritures, Recritures } from './recritures';
import { Reecriture } from './references';
import { OrdreDesRangs } from './ordre-des-rangs';
import { axeDe, Retraits } from './retraits';

type Envoi = (type: string, payload?: Record<string, any>, id?: string) => void;

export const AUCUNE_LIGNE = 'Aucune ligne trouvée.';

const DELAI = 400;
/** Attente d'une case en cours de saisie, jamais refermée de force. Au-delà, Grolot renouvelle sa demande ; moins que l'attente de la page hôte (120 s). */
const LIMITE_SAISIE = 60_000;
const SONDE_SAISIE = 50;
export const SAISIE_EN_COURS = 'Une saisie est en cours.';
/** Rien ne s'écrit avant `sheet:bind` : les lignes de Grolot n'ont pas encore de place à l'écran. */
export const NON_LIE = 'Le classeur n’est pas lié.';
/** Attente du classeur : `document:opened` part avant la fin du chargement du fichier par l'éditeur. */
const ATTENTE_CLASSEUR = 90_000;
const SONDE_CLASSEUR = 100;

async function classeurCharge(): Promise<void> {
  const limite = Date.now() + ATTENTE_CLASSEUR;
  await waitForDocumentContentReady(ATTENTE_CLASSEUR);
  while (!cadre() && Date.now() < limite) await new Promise((fin) => setTimeout(fin, SONDE_CLASSEUR));
}

/** Ce que le tableur sait d'une feuille du classeur lié, pour refuser un geste qui casserait ses lignes. */
export interface ReglesFeuilles {
  /** Rôle de la feuille `wsId` dans le classeur lié ; null hors classeur. */
  role(wsId: string): Role | null;
  /** La ligne à cette position est-elle liée à un article (suppression refusée par Grolot) ? */
  ligneLiee(wsId: string, position: number): boolean;
}

export class PontGrolot implements ReglesFeuilles, LocalisationCases, ClasseurImport {
  private ombre = new Ombre();
  private lie = false;
  private ecritures = new Ecritures();
  private structures: (Structure & { gestes: readonly object[] })[] = [];
  /** Gestes que l'éditeur est en train de défaire ou de refaire. */
  private rejoues: readonly object[] | null = null;
  private recritures = new Recritures();
  private recus = new ContenusRecus();
  private retraits = new Retraits();
  private ordre = new OrdreDesRangs();
  private allers = new AllersRetours();
  /** Feuille de départ retirée à l'ouverture : Grolot la garde si elle a servi ailleurs entre-temps. */
  private depart: string | null = null;
  private sales = new Set<string>();
  private toutSale = false;
  private minuteur: ReturnType<typeof setTimeout> | null = null;
  private fenetre: any = null;
  private gestes: GestesOuverts | null = null;
  /** Feuilles enregistrées dont le nom est grisé (feuilles de l'autre onglet de l'étude). */
  private attenuees = new Set<string>();

  constructor(private envoyer: Envoi) {}

  private win(): any {
    const win = cadre();
    if (!win) throw new Error('Aucun classeur ouvert.');
    if (win !== this.fenetre) this.accrocher(win);
    return win;
  }

  /** Accroches sur le modèle : insertions et suppressions de lignes et de colonnes, toute écriture. */
  private accrocher(win: any): void {
    if (this.fenetre) this.delier();
    this.fenetre = win;
    this.gestes = new GestesOuverts(win);
    const signalerStructure = (evenement: Structure) => this.structure(evenement);
    const signalerEcriture = (wsId: string | null) => this.salir(wsId);
    const proto = win.AscCommonExcel.Worksheet.prototype;
    const accroche = (nom: string, fabrique: (ws: any, a: number, b: number) => Structure) => {
      const origine = proto[nom];
      if (origine.__grolot) return;
      const remplacee = function (this: any, a: number, b: number, ...reste: any[]) {
        const resultat = origine.call(this, a, b, ...reste);
        signalerStructure(fabrique(this, a, b));
        return resultat;
      };
      (remplacee as any).__grolot = true;
      proto[nom] = remplacee;
    };
    accroche('_insertRowsBefore', (ws, a, b) => ({ type: 'lignes+', ws: String(ws.getId()), position: a, nombre: b }));
    accroche('_removeRows', (ws, a, b) => ({ type: 'lignes-', ws: String(ws.getId()), debut: a, fin: b }));
    accroche('_insertColsBefore', (ws, a, b) => ({
      type: 'colonnes+',
      ws: String(ws.getId()),
      position: a,
      nombre: b,
    }));
    accroche('_removeCols', (ws, a, b) => ({ type: 'colonnes-', ws: String(ws.getId()), debut: a, fin: b }));

    // Le moteur passe ici chaque formule qu'il recalcule : la feuille où l'on tape, et celles qui la lisent.
    const cellule = win.AscCommonExcel.Cell.prototype;
    const recalculer = cellule._updateCellValue;
    if (!recalculer.__grolot) {
      const noter = (wsId: string) => {
        if (this.ombre.recalculees.has(wsId)) return;
        this.ombre.recalculees.add(wsId);
        if (!this.muet()) this.envoyerPlusTard();
      };
      cellule._updateCellValue = function (this: any, ...args: any[]) {
        const resultat = recalculer.apply(this, args);
        noter(String(this.ws.getId()));
        return resultat;
      };
      cellule._updateCellValue.__grolot = true;
    }

    // Feuille ouverte par l'utilisateur : la page en tire l'onglet de l'étude. Une activation demandée par la
    // page passe par sansEcho et ne revient pas.
    win.Asc.editor.asc_registerCallback?.('asc_onActiveSheetChanged', () => this.feuilleOuverte());
    win.Asc.editor.asc_registerCallback?.('asc_onSheetsChanged', () => this.griser());

    ecouterRecritures(win, (...recrite) => {
      if (!this.muet()) this.recritures.noter(...recrite);
    });
    const historique = win.AscCommon.History;
    const ajout = historique.Add;
    if (!ajout.__grolot) {
      historique.Add = function (this: any, ...args: any[]) {
        signalerEcriture(typeof args[2] === 'string' || typeof args[2] === 'number' ? String(args[2]) : null);
        return ajout.apply(this, args);
      };
      historique.Add.__grolot = true;
      garderCeQuiSeRetablit(historique);
      for (const nom of ['Undo', 'Redo'] as const) {
        const origine = historique[nom];
        historique[nom] = (...args: any[]) =>
          this.rejouer(win, nom === 'Undo', Boolean(args[0]?.All), () => origine.apply(historique, args));
      }
    }
  }

  /** Défait ou refait un geste d'ici sans emporter ce qui a été reçu depuis ; l'emporterait-il, il ne se défait plus. */
  private rejouer(win: any, annuler: boolean, tous: boolean, jouer: () => unknown): unknown {
    const { Points: gestes, Index: rang } = win.AscCommon.History;
    const points = annuler ? gestes.slice(tous ? 0 : Math.max(rang, 0), rang + 1) : gestes.slice(rang + 1, rang + 2);
    // Une ligne ou une feuille tout juste rendue n'a pas encore ses identifiants : ce qui y a été reçu ne la suivrait pas.
    if (
      !this.recus.vides &&
      (this.structures.length || feuilles(win).some((ws) => !this.ombre.parWs(String(ws.getId()))))
    )
      this.vider();
    const remettre = this.muet()
      ? () => {}
      : this.recus.proteger(win, this.ombre.feuilles, this.structures, points, annuler, (...recrite) =>
          this.recritures.noter(...recrite),
        );
    if (!remettre) {
      renoncer(win.AscCommon.History, annuler);
      return false;
    }
    this.rejoues = points;
    let resultat: unknown;
    try {
      resultat = jouer();
    } finally {
      this.rejoues = null;
    }
    remettre();
    this.salir(null);
    return resultat;
  }

  private feuilleOuverte(): void {
    this.griser();
    if (this.muet()) return;
    const api = this.fenetre?.Asc?.editor;
    const ws = api?.wbModel?.getActiveWs?.();
    const feuille = ws ? this.ombre.parWs(String(ws.getId())) : undefined;
    if (feuille) this.envoyer('sheet:shown', { feuille: feuille.id });
  }

  /** Grisé des noms des feuilles de l'autre onglet, par leur nom courant dans la barre des onglets. */
  griser(): void {
    const doc: Document | undefined = this.fenetre?.document;
    if (!doc) return;
    let style = doc.getElementById('grolot-feuilles-attenuees') as HTMLStyleElement | null;
    if (!style) {
      style = doc.createElement('style');
      style.id = 'grolot-feuilles-attenuees';
      doc.head.appendChild(style);
    }
    const echapper = (nom: string) => nom.replace(/\\/g, '\\\\').replace(/"/g, '\\"');
    const regles = [...this.attenuees]
      .map((id) => this.ombre.parId(id)?.nom)
      .filter((nom): nom is string => !!nom)
      .map(
        (nom) =>
          `#statusbar_bottom li[data-label="${echapper(nom)}"]:not(.active) > span { color: #8a8a8a !important; }`,
      );
    style.textContent = regles.join('\n');
  }

  private structure(evenement: Structure): void {
    if (this.ecritures.signales) {
      this.ecritures.signales.push(evenement);
      return;
    }
    if (this.muet()) return;
    const { Points: gestes, Index: rang } = this.win().AscCommon.History;
    this.structures.push({ ...evenement, gestes: this.rejoues ?? gestes.slice(rang, rang + 1) });
    this.salir(evenement.ws);
  }

  /** Rien à renvoyer à Grolot : hors classeur lié, ou pendant une de ses écritures. */
  private muet(): boolean {
    return !this.lie || this.ecritures.silences > 0;
  }

  private salir(wsId: string | null): void {
    if (this.muet()) return;
    if (wsId) this.sales.add(wsId);
    else this.toutSale = true;
    this.envoyerPlusTard();
  }

  /** Envoie ce qui reste dû après un court délai, que chaque changement repousse. */
  private envoyerPlusTard(): void {
    if (this.minuteur) clearTimeout(this.minuteur);
    this.minuteur = this.enAttente() ? setTimeout(() => this.vider(), DELAI) : null;
  }

  /** Une case est en cours de saisie, ou l'éditeur termine une action : le modèle ne se lit ni ne s'écrit. */
  private occupe(win: any): boolean {
    return Boolean(win.Asc.editor.isLongAction?.() || win.Asc.editor.isCellEdited);
  }

  /**
   * Attend la fin de la saisie en cours, et du geste ouvert avec `gestes`, puis envoie tout ce qui a été saisi ; un autre
   * document ouvert l'abandonne.
   */
  private async saisieTerminee(gestes = false): Promise<void> {
    const win = this.win();
    const { ecritures } = this;
    const limite = Date.now() + LIMITE_SAISIE;
    while (this.occupe(win) || (gestes && this.gestes?.ouvert())) {
      if (Date.now() > limite || this.ecritures !== ecritures) throw new Error(SAISIE_EN_COURS);
      await new Promise((fin) => setTimeout(fin, SONDE_SAISIE));
    }
    this.vider();
  }

  /** Valide la case en cours de saisie, comme Entrée. */
  private validerLaSaisie(): void {
    const { editor } = this.win().Asc;
    if (editor.isCellEdited) editor.asc_closeCellEditor?.();
  }

  /** On quitte l'écran : la case ouverte est validée, puis tout part. Une formule fausse, elle, reste ouverte. */
  private async toutRendre(): Promise<void> {
    this.validerLaSaisie();
    await this.saisieTerminee();
  }

  /** Calcule et envoie les changements faits dans l'éditeur depuis le dernier envoi. */
  vider(): void {
    if (this.minuteur) clearTimeout(this.minuteur);
    this.minuteur = null;
    if (this.muet()) return;
    const win = this.win();
    if (this.occupe(win)) {
      this.minuteur = setTimeout(() => this.vider(), DELAI);
      return;
    }
    const ops: Operation[] = [];
    const presentes = feuilles(win);
    const renommee = (ws: any) => ws.getName() !== (this.ombre.parWs(String(ws.getId()))?.nom ?? ws.getName());
    const montrees = presentes.map((ws) => String(ws.getId()));
    const ids = new Set(montrees);
    const retiree = this.ombre.feuilles.some(({ wsId }) => !ids.has(wsId));
    const rejoues = this.structures.length > 0 || retiree;
    const recrites = rejoues || !this.recritures.vides || presentes.some(renommee);
    this.ombre.reecriture = recrites
      ? new Reecriture(this.ombre.feuilles, [...this.structures], this.recritures)
      : null;
    this.recritures = new Recritures();
    for (const { gestes, ...evenement } of this.structures.splice(0)) {
      const [suite, axe, feuille] = [ops.length, axeDe(evenement), this.ombre.parWs(evenement.ws)];
      if (feuille) this.ordre.tenir(evenement.ws, axe, feuille[axe]);
      this.ombre.structure(evenement, ops);
      const ids = ops[suite]?.ids;
      const anciens = this.retraits.suivre(evenement, ids, gestes, win.AscCommon.History.Points);
      const rendues = anciens && Object.fromEntries(anciens.map((ancien, rang) => [ids[rang], ancien]));
      if (feuille && ids && 'position' in evenement) {
        const suivant = feuille[axe][evenement.position + evenement.nombre];
        this.ordre.ajouter(evenement.ws, axe, ids, suivant, (id) => rendues?.[id]);
      }
      if (!anciens) continue;
      ops[suite].rendues = rendues;
      this.recus.renommer(evenement.ws, { [axe]: anciens }, { [axe]: ids });
    }
    for (const feuille of this.ombre.feuilles.slice()) {
      if (ids.has(feuille.wsId)) continue;
      this.ombre.feuilles.splice(this.ombre.feuilles.indexOf(feuille), 1);
      this.recus.retirer(feuille);
      const op: Operation = { op: 'feuille.supprimer', feuille: feuille.id };
      if (feuille.wsId === this.depart) op.si_vide = true;
      ops.push(op);
    }
    // Les noms, puis les feuilles ajoutées : les formules qui suivent les citent.
    ops.push(...renommages(this.ombre.feuilles, new Map(presentes.map((ws) => [String(ws.getId()), ws.getName()]))));
    let place = ops.length;
    presentes.forEach((ws) => {
      const wsId = String(ws.getId());
      const feuille = this.ombre.parWs(wsId);
      if (!feuille) {
        const creee = this.ombre.creer(lireFeuille(ws, win), montrees);
        this.recus.rendre(creee.feuille);
        const [creation, ...contenu] = creee.ops;
        ops.splice(place, 0, creation);
        place += 1;
        ops.push(...contenu);
        return;
      }
      const saisie = this.toutSale || this.sales.has(wsId);
      if (saisie || this.ombre.recalculees.has(wsId))
        ops.push(...this.ombre.ecarts(feuille, lireFeuille(ws, win), saisie));
    });
    if (rejoues) ops.push(...this.ombre.formulesPerduesAilleurs(ops));
    ops.push(...rangements(this.ombre.feuilles, montrees));
    this.sales.clear();
    this.ombre.recalculees.clear();
    this.toutSale = false;
    nommerLesFeuillesCitees(ops, this.ombre.feuilles);
    if (ops.length) {
      this.envoyer('sheet:changes', { operations: ops });
      // Un renommage change le nom visé par le grisé.
      if (ops.some((op) => op.op === 'feuille.modifier' && 'nom' in op)) this.griser();
    }
  }

  /** Joue une demande de Grolot sans la lui renvoyer. Ce que `vider` n'a pas pu envoyer (case ouverte) reste dû. */
  private async sansEcho<T>(fn: () => Promise<T>): Promise<T> {
    this.vider();
    try {
      return await this.ecritures.enSilence(fn);
    } finally {
      this.envoyerPlusTard();
    }
  }

  private enAttente(): boolean {
    return this.toutSale || this.structures.length > 0 || this.sales.size > 0 || this.ombre.recalculees.size > 0;
  }

  instantane(): Record<string, any> {
    const win = this.win();
    ecarterCasesVides(win);
    const ombre = new Ombre();
    const presentes = feuilles(win);
    const montrees = presentes.map((ws) => String(ws.getId()));
    const resultat = presentes.map((ws) => {
      const { feuille } = ombre.creer(lireFeuille(ws, win), montrees);
      return ombre.exporter(feuille);
    });
    return { feuilles: resultat };
  }

  role(wsId: string): Role | null {
    return this.lie ? (this.ombre.parWs(wsId)?.role ?? null) : null;
  }

  ligneLiee(wsId: string, position: number): boolean {
    const feuille = this.lie ? this.ombre.parWs(wsId) : undefined;
    const id = feuille?.lignes[position];
    return Boolean(id && feuille?.liees.has(id));
  }

  async lier(instantane: Instantane): Promise<void> {
    const win = this.win();
    const { ecritures } = this;
    return ecritures.aSonTour(async () => {
      await chargerPolices(
        win,
        instantane.feuilles.flatMap(({ cellules }) => cellules),
      );
      if (this.ecritures !== ecritures) throw new Error(NON_LIE);
      await this.alignerEcran(win, instantane);
    });
  }

  private async alignerEcran(win: any, instantane: Instantane): Promise<void> {
    const { ombre, ecritures } = this;
    this.lie = false;
    const { aCompleter, depart } = await ecritures
      .enSilence(() => aligner(win, ombre, instantane))
      .finally(() => {
        if (this.ecritures !== ecritures) return;
        this.structures = [];
        this.recritures = new Recritures();
        this.sales.clear();
      });
    if (this.ecritures !== ecritures) throw new Error(NON_LIE);
    this.depart = depart;
    this.lie = true;
    // Mise en forme du fichier que Grolot ne connaît pas encore, feuille de départ retirée : envoyées comme un changement.
    for (const wsId of depart ? [...aCompleter, depart] : aCompleter) this.salir(wsId);
    this.envoyerPlusTard();
  }

  async appliquer(operations: Operation[], origine?: Origine): Promise<void> {
    const win = this.win();
    const { ecritures } = this;
    return ecritures.aSonTour(async () => {
      await chargerPolices(
        win,
        operations.flatMap((op) => op.cellules ?? []),
      );
      if (this.ecritures === ecritures && this.lie) await this.saisieTerminee(operations.some(deplaceLesPlaces));
      if (this.ecritures !== ecritures || !this.lie) throw new Error(NON_LIE);
      const signales: Structure[] = [];
      ecritures.signales = signales;
      try {
        const { recus, retraits, ordre, allers } = this;
        await this.sansEcho(() =>
          appliquer(win, this.ombre, operations, signales, { recus, retraits, ordre, allers, origine }),
        );
      } finally {
        ecritures.signales = null;
      }
    });
  }

  /** Affiche la feuille enregistrée `id` (sans effet si elle n'est pas dans le classeur). */
  async activer(id: string): Promise<boolean> {
    const feuille = this.lie ? this.ombre.parId(id) : undefined;
    if (!feuille) return false;
    const api = this.win().Asc.editor;
    const ws = api.wbModel.getWorksheetByName(feuille.nom);
    if (!ws) return false;
    // Comme un clic sur l'onglet : la vue suit, pas seulement le modèle.
    await this.sansEcho(async () => api.asc_showWorksheet(ws.getIndex()));
    return true;
  }

  /**
   * Ouvre la feuille enregistrée `id` et sélectionne ses lignes `lignes` (identifiants de Grolot ; une plage par suite
   * de lignes), la première active et à l'écran : lignes entières, ou seulement leur case de la colonne `colonne`
   * quand la feuille la connaît. Rend les lignes trouvées et la colonne retenue (null : lignes entières) ; aucune
   * ligne : rien ne bouge.
   */
  async selectionner(
    id: string,
    lignes: unknown[],
    colonne?: unknown,
  ): Promise<{ lignes: string[]; colonne: string | null }> {
    const feuille = this.lie ? this.ombre.parId(id) : undefined;
    const win = this.win();
    const api = win.Asc.editor;
    const ws = feuille ? api.wbModel.getWorksheetById?.(feuille.wsId) : undefined;
    if (!feuille || !ws) throw new Error(AUCUNE_LIGNE);
    // Une saisie en cours est validée et envoyée avant : les positions des lignes sont alors à jour.
    this.validerLaSaisie();
    this.vider();
    const trouvees = [...new Set(lignes.map(String))].filter((ligne) => feuille.lignes.includes(ligne));
    if (!trouvees.length) throw new Error(AUCUNE_LIGNE);
    const blocs = intervalles(trouvees.map((ligne) => feuille.lignes.indexOf(ligne)));
    const position = typeof colonne === 'string' ? feuille.colonnes.indexOf(colonne) : -1;
    const [c1, c2] = position >= 0 ? [position, position] : [0, win.AscCommon.gc_nMaxCol0];
    await this.sansEcho(async () => {
      if (api.wbModel.getActiveWs() !== ws) api.asc_showWorksheet(ws.getIndex());
      // La dernière plage porte la cellule active et le défilement : la première plage y va.
      const plages = [...blocs.slice(1), blocs[0]].map(({ debut, fin }) =>
        win.AscCommonExcel.Range.prototype.createFromBBox(ws, new win.Asc.Range(c1, debut, c2, fin)),
      );
      api.wb.getWorksheet().setSelection(plages);
    });
    return { lignes: trouvees, colonne: position >= 0 ? (colonne as string) : null };
  }

  /**
   * Ce qui est sélectionné dans la feuille ouverte, en identifiants de Grolot, pour le clic droit (onglet : la
   * feuille seule) ; null hors classeur lié. Les changements en attente partent d'abord : une ligne tout juste
   * saisie a déjà son identifiant.
   */
  contexte(onglet = false): Contexte | null {
    if (!this.lie) return null;
    this.vider();
    const ws = this.win().Asc.editor.wbModel?.getActiveWs?.();
    if (!ws) return null;
    const feuille = this.ombre.parWs(String(ws.getId()));
    if (onglet) return { feuille: feuille?.id ?? null, onglet: true };
    const plages: { r1: number; r2: number; c1: number; c2: number }[] = ws.selectionRange?.ranges ?? [];
    return {
      feuille: feuille?.id ?? null,
      lignes: identifiants(
        feuille?.lignes ?? [],
        plages.map((p) => ({ debut: p.r1, fin: p.r2 })),
      ),
      colonnes: identifiants(
        feuille?.colonnes ?? [],
        plages.map((p) => ({ debut: p.c1, fin: p.c2 })),
      ),
    };
  }

  /**
   * Case de l'éditeur désignée par les identifiants de Grolot ; null hors classeur lié ou pour une case que Grolot
   * ne connaît pas, undefined tant que des insertions ou suppressions de lignes attendent d'être lues.
   */
  localiser(feuille: string, ligne: string, colonne: string): CaseEditeur | null | undefined {
    if (!this.lie) return null;
    if (this.structures.length) this.vider();
    if (this.structures.length) return undefined;
    const enregistree = this.ombre.parId(feuille);
    const l = enregistree?.lignes.indexOf(ligne) ?? -1;
    const c = enregistree?.colonnes.indexOf(colonne) ?? -1;
    return enregistree && l >= 0 && c >= 0 ? { wsId: enregistree.wsId, ligne: l, colonne: c } : null;
  }

  estLie(): boolean {
    return this.lie;
  }

  idFeuille(wsId: string): string | undefined {
    return this.lie ? this.ombre.parWs(wsId)?.id : undefined;
  }

  /** Ouvre la feuille `wsId` comme un clic sur son onglet : sheet:shown part, même si elle était déjà ouverte. */
  montrer(wsId: string): void {
    const api = this.win().Asc.editor;
    const ws = api.wbModel.getWorksheetById?.(wsId);
    if (!ws) return;
    if (api.wbModel.getActiveWs() === ws) this.feuilleOuverte();
    else api.asc_showWorksheet(ws.getIndex());
  }

  delier(): void {
    this.lie = false;
    this.ombre = new Ombre();
    this.ecritures = new Ecritures();
    this.depart = null;
    this.structures = [];
    this.recritures = new Recritures();
    this.recus.vider();
    this.retraits.vider();
    this.ordre.vider();
    this.allers.vider();
    this.sales.clear();
    this.toutSale = false;
  }

  /** Répond `type` une fois `demande` faite, ou `sheet:busy:error` si une saisie ou une action de l'éditeur dure. */
  private async repondre(type: string, demande: () => Promise<void>, id?: string): Promise<void> {
    try {
      await demande();
      this.envoyer(type, {}, id);
    } catch (erreur) {
      if (!(erreur instanceof Error) || ![SAISIE_EN_COURS, EDITEUR_OCCUPE].includes(erreur.message)) throw erreur;
      this.envoyer('sheet:busy:error', { message: SAISIE_EN_COURS }, id);
    }
  }

  async recevoir(type: string, payload: Record<string, any>, id?: string): Promise<boolean> {
    if (type.startsWith('sheet:')) await classeurCharge();
    switch (type) {
      case 'sheet:snapshot':
        this.delier();
        this.envoyer('sheet:snapshot-ready', this.instantane(), id);
        return true;
      case 'sheet:bind':
        await this.lier(payload.instantane as Instantane);
        this.envoyer('sheet:bound', { version: payload.instantane?.version }, id);
        return true;
      case 'sheet:apply':
        await this.repondre(
          'sheet:applied',
          () => this.appliquer((payload.operations || []) as Operation[], payload.origine),
          id,
        );
        return true;
      case 'sheet:activate':
        this.envoyer('sheet:activated', { active: await this.activer(String(payload.feuille || '')) }, id);
        return true;
      case 'sheet:dim':
        this.attenuees = new Set(((payload.feuilles || []) as unknown[]).map(String));
        this.griser();
        this.envoyer('sheet:dimmed', {}, id);
        return true;
      case 'sheet:select':
        try {
          const lignes = Array.isArray(payload.lignes) ? payload.lignes : [];
          const selection = await this.selectionner(String(payload.feuille || ''), lignes, payload.colonne);
          this.envoyer('sheet:selected', selection, id);
        } catch (erreur) {
          this.envoyer('sheet:select:error', { message: erreur instanceof Error ? erreur.message : AUCUNE_LIGNE }, id);
        }
        return true;
      case 'sheet:flush':
        await this.repondre(
          'sheet:flushed',
          async () => {
            if (payload.refermer) await this.toutRendre();
            else if (payload.attendre) await this.saisieTerminee();
            else this.vider();
          },
          id,
        );
        return true;
      default:
        return false;
    }
  }
}
