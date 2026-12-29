// Application dans l'éditeur des opérations venues de Grolot : synchronisation, refus, journal d'un autre poste.

import type { AllersRetours } from './allers-retours';
import { Annulation, effetDunDeplacement, feuillesDisposees } from './annulation';
import { intervalles } from './contexte';
import type { ContenusRecus, Origine } from './contenus-recus';
import { suivreLesCoupes, type Recrite } from './coupes-suivies';
import {
  absorberFeuilles,
  ecrireFeuilles,
  EcriturePerdue,
  voisinesGardees,
  wsDe,
  type Ecrite,
} from './controle-ecriture';
import { poserFusions, poserNiveau, poserTaille, poserVolets, rendreNeuves } from './disposition';
import { cle, feuilles, lireCases, type CelluleLue, type Ecriture } from './editeur';
import { Matricielles } from './pose-matricielles';
import { memeFormule } from './formules';
import { changeLesRangs, deplaceLesPlaces, renomme } from './gestes-ouverts';
import { remanieesPar, suivreLesGestes, type Remaniees } from './gestes-suivis';
import { detacherLesListes } from './listes-suivies';
import { inserer, supprimer } from './mouvements';
import { memeNom, nomNumerote } from './noms';
import { depuisDb, feuilleVide, ident, PARTS_EGALES, type CelluleDb, type FeuilleOmbre } from './ombre';
import type { Ombre, Operation, Role, Structure } from './ombre';
import { pourLOrdreDeLEcran } from './ordre-des-formules';
import type { OrdreDesRangs } from './ordre-des-rangs';
import { OrdreEcran } from './ordre-ecran';
import { ranger } from './ordre-feuilles';
import { oublierLesOptions, suivreLaCoupe } from './places-retenues';
import { Reecriture, referencesRecrites } from './references';
import type { Retraits } from './retraits';
import { type Deplacement, suivreLaSelection } from './selection';
import { poserValidations } from './validations';

/** Lignes liées à un article, d'après le lien d'une ligne (`ligne.modifier` de Grolot). */
function suivreLien(feuille: FeuilleOmbre, ligne: string, op: Record<string, any>): void {
  const lie = 'lien' in op ? Boolean(op.lien) : 'lien_type' in op ? Boolean(op.lien_type) : undefined;
  if (lie === undefined) return;
  if (lie) feuille.liees.add(ligne);
  else feuille.liees.delete(ligne);
}

/**
 * Laisse `nom` à la feuille `id` venue de Grolot, où chaque nom est unique : une feuille nommée pareil ici n'a donc pas
 * encore ce nom chez Grolot. Elle prend le premier numéro libre, comme Grolot le fera en l'enregistrant.
 */
function libererNom(builder: any, win: any, ombre: Ombre, nom: string, id: string): void {
  const nommee = (cherche: string) => ombre.feuilles.find((f) => memeNom(f.nom, cherche));
  const autre = nommee(nom);
  if (!autre || autre.id === id) return;
  renommer(
    builder,
    win,
    autre,
    nomNumerote(nom, (libre) => Boolean(nommee(libre))),
  );
}

/** Renomme une feuille ; un nom refusé par l'éditeur arrête la demande. */
function renommer(builder: any, win: any, feuille: FeuilleOmbre, nom: string): void {
  builder.GetSheet(feuille.nom).SetName(nom);
  if (wsDe(win, feuille.wsId)?.getName() !== nom) throw new EcriturePerdue();
  feuille.nom = nom;
}

/** Ce que ce poste retient d'une demande de Grolot à l'autre, pour que Ctrl+Z ne défasse que ses propres gestes. */
type Memoire = { recus: ContenusRecus; retraits: Retraits; ordre: OrdreDesRangs; allers: AllersRetours };

/**
 * Applique des opérations de Grolot ; la copie fantôme suit sans rien émettre. `signales` : lignes et colonnes que
 * l'éditeur déplace, annoncées au fur et à mesure. Même en erreur, la copie finit telle que l'écran : ce que l'éditeur
 * n'a pas gardé n'y entre pas, une saisie qui suit part sur sa ligne, et la page relit la feuille.
 */
export async function appliquer(
  win: any,
  ombre: Ombre,
  operations: Operation[],
  signales: Structure[],
  { recus, retraits, ordre, allers, origine }: Memoire & { origine?: Origine },
): Promise<void> {
  const suivi: Suivi = {
    touchees: new Set(),
    deplacements: [],
    ajouts: [],
    remanies: [],
    supprimees: [],
    demandees: new Map(),
    suivies: new Map(),
    recrites: [],
    aRelever: origine === 'ailleurs' && win.AscCommon.History.Points.length > 0,
    cases: new Map(),
    ecran: new OrdreEcran(ombre, signales),
    ordre,
  };
  const { touchees, supprimees, demandees, suivies, ecran } = suivi;
  const cases = operations.every(({ op }) => op === 'cellules.ecrire') ? suivi.cases : undefined;
  const avant = new Map(ombre.feuilles.map((feuille) => [feuille, feuille.cellules]));
  let ecrites = new Map<FeuilleOmbre, Ecrite>();
  let gardees = true;
  let commencee = false;
  const annulation = new Annulation(win.AscCommon.History);
  const listees = feuillesDisposees(operations, ombre, ['validations']);
  const bougees = remaniees(operations, ombre);
  // Les listes qu'un geste a déplacées avec ses lignes suivent d'elles-mêmes, une fois Grolot passé.
  const sansListe = annulation.points.map((geste) =>
    detacherLesListes(win, [geste], listees, remanieesPar(win, geste, bougees.deplacees)),
  );
  annulation.oublier(new Set(sansListe.flatMap((vides) => [...vides])));
  const deplacement = effetDunDeplacement(operations, ombre);
  // Venu d'ailleurs, même le retrait d'une ligne vide sort de la pile, sauf si les gestes d'avant ne peuvent pas suivre.
  const { points, index } = annulation;
  const deplace = operations.some((op) => deplaceLesPlaces(op) || renomme(op));
  const suivre =
    deplace && (deplacement === 'effacer' || origine === 'ailleurs')
      ? ouRien(() =>
          suivreLesGestes(win, points, index, recus.textesGardes(), bougees, (ws, axe, de) =>
            ordre.rangsDe(ws, axe, 'ids' in de ? de.ids : retraits.idsDe(de.donnees)),
          ),
        )
      : null;
  const disposee = origine === 'ailleurs' && annulation.concernent(win, feuillesDisposees(operations, ombre));
  try {
    const ecriture = (builder: any) => {
      commencee = true;
      const actif = builder.GetActiveSheet?.();
      ecrire(win, builder, ombre, operations, suivi);
      actif?.SetActive?.();
    };
    ecrites = await ecrireFeuilles(win, touchees, ecriture, cases);
  } finally {
    for (const { feuille, index } of supprimees.reverse()) {
      if (!wsDe(win, feuille.wsId)) continue;
      ombre.feuilles.splice(index, 0, feuille);
      touchees.add(feuille);
      gardees = false;
    }
    if (ecran.defaire()) gardees = false;
    const deplacements = suivi.deplacements.filter(({ enBout }) => !enBout);
    const deplacee = deplacements.length > 0 || operations.some((op) => changeLesRangs(op) || renomme(op));
    if (deplacee) oublierLesOptions(win);
    if (touchees.size || supprimees.length) {
      suivreLaCoupe(win, deplacements);
      const retiree = gardees && suivreLaSelection(win, deplacements);
      // Un menu ouvert sur ce qui vient de partir ou de changer de rang agirait sur ce qui a pris sa place.
      if (retiree || operations.some(changeLesRangs)) win.Common?.UI?.Menu?.Manager?.hideAll?.();
      win.Asc.editor.wb.drawWS();
    }
    const deplacees = new Set(deplacements.map(({ wsId }) => wsId));
    if (!absorberFeuilles(win, ombre, touchees, ecrites, { cases, contenus: demandees, deplacees })) gardees = false;
    for (const feuille of touchees)
      if (!voisinesGardees(avant.get(feuille) ?? new Map(), feuille, demandees)) gardees = false;
    if (!commencee) annulation.terminer('sortir');
    else {
      const intacte = gardees && !disposee;
      // Une ligne ajoutée en bout de feuille ne déplace rien à l'écran, mais compte pour celles qu'un geste d'ici a retirées.
      const suivis = deplacee || suivi.deplacements.length > 0;
      const suite = intacte && suivis && suivre ? ouRien(() => suivre(suivi.deplacements)) : null;
      if (suite) annulation.oublier(suite.vides);
      if (suivi.remanies.length) allers.noter(suivi.remanies, suite?.suivies ?? new Map());
      annulation.terminer(suite || (intacte && !deplacee) ? 'sortir' : intacte ? deplacement : 'effacer');
    }
    const enPile = win.AscCommon.History.Points.length > 0;
    const perdues = enPile
      ? coupesPerdues(win, ombre, annulation, recus, suivi, !gardees || operations.some(renomme))
      : null;
    if (enPile && !perdues) annulation.terminer('effacer');
    if (perdues) {
      const { points } = annulation;
      const rendues = retraits.rendues(points);
      for (const feuille of touchees)
        recus.noter(win, feuille, avant.get(feuille) ?? new Map(), demandees, suivies, points, origine, rendues);
      for (const [wsId, ids] of perdues) recus.figer(wsId, ids, points);
      if (origine === 'ailleurs') recus.noterLesTailles(ombre.feuilles, operations, points);
    } else recus.vider();
    // Un texte d'avant nommerait une feuille par son ancien nom, qu'une autre a pu prendre.
    if (!perdues || operations.some(renomme)) allers.vider();
  }
  if (gardees) return;
  // L'écran n'est pas celui de Grolot : ses résultats n'y valent rien, la page relit la feuille.
  ombre.recalculees.clear();
  throw new EcriturePerdue();
}

/**
 * Cases dont un geste d'ici rendrait une formule sans qu'on sache où sont parties les cases qu'elle lit, coupées ailleurs :
 * par feuille de l'éditeur, leurs identifiants. Null quand ces gestes ne peuvent plus se défaire.
 */
function coupesPerdues(
  win: any,
  ombre: Ombre,
  { points, index }: Annulation,
  recus: ContenusRecus,
  { recrites, suivies, demandees, deplacements, supprimees }: Suivi,
  illisibles: boolean,
): Map<string, string[]> | null {
  const perdues = new Map<string, string[]>();
  if (!recrites.length) return perdues;
  const parFeuille = new Map(ombre.feuilles.map((feuille) => [feuille.wsId, feuille]));
  const idDe = (ws: string, ligne: number, colonne: number) => {
    const feuille = parFeuille.get(ws);
    return ident(feuille?.lignes[ligne] ?? '', feuille?.colonnes[colonne] ?? '');
  };
  // Des places prises avant et après un autre changement de la même demande ne se comparent pas.
  const deplacees = deplacements.some(({ enBout }) => !enBout) || supprimees.length > 0;
  const comparables = !illisibles && !deplacees;
  // Une formule que l'autre a retapée ensuite ne dit plus où sont ses cases.
  const siennes = comparables ? recrites.filter(({ id }) => suivies.get(id) !== false) : null;
  const places = ouRien(() =>
    suivreLesCoupes(win, points, index, recus.textesGardes(), siennes, (...place) => demandees.has(idDe(...place))),
  );
  for (const { ws, ligne, colonne } of places ?? [])
    perdues.set(ws, [...(perdues.get(ws) ?? []), idDe(ws, ligne, colonne)]);
  return places && perdues;
}

/** De quoi retirer de l'écran les lignes et les colonnes qu'une demande y a ajoutées, de la dernière à la première. */
const sansLesAjouts = (ajouts: Ajout[]): Structure[] =>
  ajouts
    .flatMap(({ feuille, axe, ids }) =>
      intervalles(ids.map((id) => feuille[axe].indexOf(id)).filter((rang) => rang >= 0)).map((bornes): Structure => ({
        type: `${axe}-`,
        ws: feuille.wsId,
        ...bornes,
      })),
    )
    .sort((a, b) => ('debut' in b ? b.debut : 0) - ('debut' in a ? a.debut : 0));

/** La pile d'annulation ne fait jamais refuser une écriture : ce qu'elle ne sait pas suivre l'efface. */
function ouRien<T>(relever: () => T): T | null {
  try {
    return relever();
  } catch (erreur) {
    console.error('Annulation non suivie', erreur);
    return null;
  }
}

/** Feuilles de l'éditeur dont ces opérations déplacent les lignes ou les colonnes, ou qu'elles retirent. */
function remaniees(operations: Operation[], ombre: Ombre): Remaniees {
  const visees = (motif: RegExp) =>
    new Set(operations.flatMap(({ op, feuille }) => (motif.test(op) ? (ombre.parId(feuille)?.wsId ?? []) : [])));
  return {
    deplacees: visees(/^(lignes|colonnes)\./),
    retirees: visees(/^feuille\.supprimer$/),
    // Une feuille créée prend parfois le nom d'une autre, qui en change.
    renommage: operations.some((operation) => operation.op === 'feuille.creer' || renomme(operation)),
  };
}

/** Lignes ou colonnes qu'une demande ajoute. */
type Ajout = { feuille: FeuilleOmbre; axe: 'lignes' | 'colonnes'; ids: string[] };

/** Ce qu'une demande a touché, pour en contrôler le résultat. */
type Suivi = {
  touchees: Set<FeuilleOmbre>;
  deplacements: Deplacement[];
  ajouts: Ajout[];
  /** Lignes et colonnes ajoutées ou retirées, chacune par le premier identifiant qu'elle a eu. */
  remanies: string[];
  supprimees: { feuille: FeuilleOmbre; index: number }[];
  /** Dernier contenu écrit dans chaque case, par ses identifiants. */
  demandees: Map<string, CelluleLue>;
  /** Les mêmes, par leur place : juste tant qu'aucune ligne ni colonne ne bouge. */
  cases: Map<FeuilleOmbre, Set<string>>;
  /**
   * Cases écrites par un autre : faux dès qu'une écriture change ce que la case montre, vrai pour une formule écrite telle
   * que l'éditeur l'a déjà récrite en remaniant une feuille.
   */
  suivies: Map<string, boolean>;
  /** Parmi elles, les formules que Grolot dit seulement récrites, et que l'écran montre encore telles qu'avant. */
  recrites: Recrite[];
  aRelever: boolean;
  ecran: OrdreEcran;
  ordre: OrdreDesRangs;
};

const recritLesFormules = (operation: Operation) =>
  /^(lignes|colonnes)\.|^feuille\.supprimer$/.test(operation.op) || renomme(operation);

/**
 * Relève, avant de les écrire, les cases qui changent, et les formules que l'éditeur a déjà récrites ainsi. `dites` : celles
 * que l'éditeur de l'autre a récrites sans qu'il y touche.
 */
function releverLesSuivies(
  ws: any,
  { feuilles: connues }: Ombre,
  feuille: FeuilleOmbre,
  ids: string[],
  ecritures: Ecriture[],
  suivi: Suivi,
  remaniee: boolean,
  dites: ReadonlySet<string>,
): void {
  const { suivies, recrites, ajouts } = suivi;
  let sansAjouts: Reecriture | null = null;
  // Une ligne ajoutée au bord d'une plage l'agrandit : la formule n'en lit pas moins ses cases d'avant, à leur place.
  const litAussiUnAjout = (avant: string, apres: string) => {
    if (!ajouts.length) return false;
    sansAjouts ??= new Reecriture(connues, sansLesAjouts(ajouts));
    return sansAjouts.memesCases(avant, apres, feuille.id);
  };
  const places = ecritures.map(({ ligne, colonne }) => cle(ligne, colonne));
  const montrees = lireCases(ws, places);
  ecritures.forEach(({ ligne, colonne, cellule }, rang) => {
    const [id, montree] = [ids[rang], montrees.get(places[rang]) ?? { t: 's' as const, v: '' }];
    if (!PARTS_EGALES.contenu(montree, cellule)) {
      const [avant, apres] = [montree.f ?? '', cellule.f ?? ''];
      const suivie = dites.has(id) && suivies.get(id) !== false && avant && apres && referencesRecrites(avant, apres);
      suivies.set(id, Boolean(suivie));
      // La même formule n'a changé que de cases remplies : sa place s'est libérée, ou ne l'est plus.
      if (suivie && !memeFormule(avant, apres) && !litAussiUnAjout(avant, apres))
        recrites.push({ id, ws: feuille.wsId, ligne, colonne, avant, apres });
    } else if (cellule.f && remaniee && !suivies.has(id)) suivies.set(id, true);
  });
}

/** Écrit les opérations dans l'éditeur, action ouverte. Une opération inconnue vient d'une version plus récente de Grolot. */
function ecrire(win: any, builder: any, ombre: Ombre, operations: Operation[], suivi: Suivi): void {
  const { touchees, deplacements, ajouts, remanies, supprimees, demandees, aRelever, cases, ecran, ordre } = suivi;
  const matricielles = new Matricielles();
  let remaniee = false;
  for (const op of operations) {
    if (recritLesFormules(op)) {
      matricielles.poser(win);
      remaniee = true;
    }
    if (op.op === 'feuille.creer') {
      if (ombre.parId(op.id)) continue;
      const nom = String(op.nom);
      libererNom(builder, win, ombre, nom, op.id);
      builder.AddSheet(nom);
      const ws = feuilles(win).find((item) => item.getName() === nom);
      if (!ws) throw new EcriturePerdue();
      const feuille = feuilleVide(op.id, String(ws.getId()), nom, (op.role as Role) || 'libre');
      ombre.feuilles.splice(feuilles(win).indexOf(ws), 0, feuille);
      if (typeof op.position === 'number') ranger(win, ombre, feuille, op.position);
      if (op.masquee) builder.GetSheet(nom).SetVisible(false);
      touchees.add(feuille);
      continue;
    }
    const feuille = op.feuille ? ombre.parId(op.feuille) : undefined;
    const sheet = feuille ? builder.GetSheet(feuille.nom) : null;
    switch (op.op) {
      case 'feuille.modifier': {
        if (!feuille || !sheet) break;
        if (op.nom) {
          libererNom(builder, win, ombre, op.nom, feuille.id);
          renommer(builder, win, feuille, op.nom);
        }
        const { op: _op, feuille: _feuille, position, ...reste } = op;
        const rangee = typeof position === 'number' && ranger(win, ombre, feuille, position);
        if (op.masquee !== undefined) sheet.SetVisible(!op.masquee);
        const ws = wsDe(win, feuille.wsId);
        if (ws && Array.isArray(op.fusions)) poserFusions(ws, ombre.plages(feuille, op.fusions));
        if (ws && op.volets && typeof op.volets === 'object') poserVolets(win, ws, op.volets);
        if (ws && Array.isArray(op.validations))
          poserValidations(win, ws, ombre.plagesValidations(feuille, op.validations));
        if (rangee || Object.keys(reste).length) touchees.add(feuille);
        break;
      }
      case 'feuille.supprimer':
        if (!feuille || !sheet) break;
        sheet.Delete();
        supprimees.push({ feuille, index: ombre.feuilles.indexOf(feuille) });
        touchees.delete(feuille);
        ombre.feuilles.splice(ombre.feuilles.indexOf(feuille), 1);
        break;
      case 'lignes.inserer':
      case 'colonnes.inserer': {
        if (!feuille || !sheet) break;
        const axe = op.op.startsWith('lignes') ? 'lignes' : 'colonnes';
        const liste = feuille[axe];
        // Une demande renouvelée ne réinsère pas ce qui est déjà là.
        const ids = op.ids.filter((id: string) => !liste.includes(id));
        if (!ids.length) break;
        ordre.tenir(feuille.wsId, axe, liste);
        ordre.ajouter(
          feuille.wsId,
          axe,
          ids,
          liste[op.position],
          (id) => op.rendues?.[id],
          op.apres,
          op.voisine_saisie,
        );
        ajouts.push({ feuille, axe, ids });
        remanies.push(...ids.map((id: string) => ordre.origineDe(id)));
        const deplacement = { wsId: feuille.wsId, axe, position: op.position, nombre: ids.length, ids } as const;
        if (op.position < liste.length) {
          touchees.add(feuille);
          const inserees = inserer(win, wsDe(win, feuille.wsId), axe, op.position, ids.length);
          if (!inserees || !ecran.suivre(ids)) throw new EcriturePerdue();
          rendreNeuves(win, wsDe(win, feuille.wsId), axe, inserees);
          deplacements.push(deplacement);
        } else {
          deplacements.push({ ...deplacement, position: liste.length, enBout: true });
          liste.push(...ids);
        }
        touchees.add(feuille);
        break;
      }
      case 'lignes.supprimer':
      case 'colonnes.supprimer': {
        if (!feuille || !sheet) break;
        const axe = op.op.startsWith('lignes') ? 'lignes' : 'colonnes';
        const ids = new Set(op.ids);
        const retirees = intervalles(feuille[axe].flatMap((id, p) => (ids.has(id) ? [p] : [])));
        remanies.push(...feuille[axe].flatMap((id) => (ids.has(id) ? [ordre.origineDe(id)] : [])));
        touchees.add(feuille);
        if (retirees.length) ordre.tenir(feuille.wsId, axe, feuille[axe]);
        for (const { debut, fin } of retirees.reverse()) {
          const nombre = fin - debut + 1;
          supprimer(win, wsDe(win, feuille.wsId), axe, debut, nombre);
          if (!ecran.suivre()) throw new EcriturePerdue();
          deplacements.push({ wsId: feuille.wsId, axe, position: debut, nombre: -nombre });
        }
        for (const id of op.ids) feuille.liees.delete(id);
        break;
      }
      case 'ligne.modifier':
      case 'colonne.modifier': {
        const axe = op.op === 'ligne.modifier' ? 'lignes' : 'colonnes';
        const id = op.op === 'ligne.modifier' ? op.ligne : op.colonne;
        const cible = ombre.feuilles.find((f) => f[axe].includes(id));
        if (!cible) break;
        if (axe === 'lignes') suivreLien(cible, id, op);
        const position = cible[axe].indexOf(id);
        const taille = axe === 'lignes' ? op.hauteur : op.largeur;
        if (taille !== undefined || op.masquee !== undefined)
          poserTaille(win, builder.GetSheet(cible.nom), axe, position, taille, op.masquee);
        const ws = wsDe(win, cible.wsId);
        if (ws && op.o !== undefined) poserNiveau(ws, axe, position, Number(op.o) || 0);
        touchees.add(cible);
        break;
      }
      case 'cellules.ecrire': {
        if (!feuille || !sheet) break;
        const ecritures: Ecriture[] = [];
        const ids: string[] = [];
        const traduire = pourLOrdreDeLEcran(win, ombre, op.ordres ?? []);
        for (const cellule of op.cellules as CelluleDb[]) {
          const [ligne, colonne] = [feuille.lignes.indexOf(cellule.l), feuille.colonnes.indexOf(cellule.c)];
          if (ligne < 0 || colonne < 0) continue;
          ids.push(ident(cellule.l, cellule.c));
          const lue = depuisDb(cellule);
          if (lue.f) lue.f = traduire(lue.f, feuille.wsId);
          ecritures.push({ ligne, colonne, cellule: lue });
        }
        const places = ecritures.map(({ ligne, colonne }) => cle(ligne, colonne));
        cases.set(feuille, new Set([...(cases.get(feuille) ?? []), ...places]));
        const dites = new Set((op.suivies ?? []).map(([l, c]: [string, string]) => ident(l, c)));
        const ws = wsDe(win, feuille.wsId);
        if (aRelever) releverLesSuivies(ws, ombre, feuille, ids, ecritures, suivi, remaniee, dites as Set<string>);
        const ecrites = matricielles.ecrire(win, sheet, feuille.wsId, ecritures);
        ecrites.forEach(({ cellule }, rang) => demandees.set(ids[rang], cellule));
        touchees.add(feuille);
        break;
      }
      default:
        throw new EcriturePerdue();
    }
  }
  matricielles.poser(win);
}
