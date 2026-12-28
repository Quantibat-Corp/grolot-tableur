// Ce qu'un autre a écrit dans une case, ou la taille qu'il a donnée à une ligne ou à une colonne, depuis un geste d'ici.
// Défaire ou refaire ce geste rendrait ce qui était là alors, et partirait comme une saisie : l'autre perdrait le sien. La
// case garde donc ce qu'elle a reçu, et un geste qui l'emporterait avec sa ligne, sa colonne ou sa feuille, ou qui
// retirerait des cases que lit une formule reçue, ne se défait plus.

import { ContenuSuivi } from './contenu-suivi';
import { lireTaille, poserLaTaille, type Axe, type Taille } from './disposition';
import { cle, executerSansTrace, lireCases, type CelluleLue, type Ecriture } from './editeur';
import { deplacentDesCases, emporte, zonesLues, type Zone } from './gestes-rejoues';
import type { Texte } from './gestes-suivis';
import { teteDe, viderEtendue } from './matrices';
import { ident, PARTS_EGALES, type FeuilleOmbre, type Operation, type Structure } from './ombre';
import { Matricielles } from './pose-matricielles';
import { deplacer } from './references';

/** D'où vient une écriture de Grolot : de quelqu'un d'autre, ou d'une saisie d'ici remise par-dessus ce que l'autre a écrit. */
export type Origine = 'ailleurs' | 'remise';

type Part = keyof typeof PARTS_EGALES;
const PARTS = Object.keys(PARTS_EGALES) as Part[];

const VIDE: CelluleLue = { t: 's', v: '' };

/** `cible` pour ces parts, `montree` pour les autres. */
const composer = (montree: CelluleLue, cible: CelluleLue, parts: Part[]): Ecriture['cellule'] => {
  const { t, v, f, m } = parts.includes('contenu') ? cible : montree;
  return {
    t,
    v,
    ...(f ? { f } : {}),
    ...(m ? { m } : {}),
    ...(parts.includes('forme') ? { s: cible.s ?? {} } : {}),
    ...(parts.includes('note') ? { n: cible.n ?? '' } : {}),
    ...(parts.includes('lien') ? { h: cible.h ?? '' } : {}),
  };
};

type Recu = {
  /** Gestes déjà faits à la réception. */
  points: WeakSet<object>;
  parts: Part[];
  /** Saisie d'ici remise par-dessus, et ce qu'elle a recouvert. */
  remise?: { saisie: ContenuSuivi; recouvert: ContenuSuivi };
};

const lacher = ({ remise }: Recu) => {
  remise?.saisie.lacher();
  remise?.recouvert.lacher();
};

/** Place d'une ligne ou d'une colonne après ces gestes ; -1 une fois retirée. */
function placeApres(rang: number, wsId: string, axe: Axe, gestes: Structure[]): number {
  let place = rang;
  for (const geste of gestes) {
    if (place < 0 || geste.ws !== wsId || !geste.type.startsWith(axe)) continue;
    place = deplacer([place, place], geste)?.[0] ?? -1;
  }
  return place;
}

/** Lignes ou colonnes retirées ici par `geste`, à cette place. */
type Retrait = {
  geste: object;
  ws: string;
  axe: Axe;
  position: number;
  nombre: number;
  ids: string[];
};

/** Rangs d'une feuille par identifiant, lignes puis colonnes. */
const rangsDe = ({ lignes, colonnes }: FeuilleOmbre) =>
  [lignes, colonnes].map((ids) => new Map(ids.map((id, rang) => [id, rang])));

/** Cases reçues à l'écran : leur place, leur contenu et, remplie par une formule posée ailleurs, sa première case. */
type Lecture = { places: Map<string, [number, number]>; cellules: Map<string, CelluleLue>; tetes: Map<string, string> };
type Recue = [id: string, recu: Recu];

export class ContenusRecus {
  /** Par feuille de l'éditeur, puis par identifiants de ligne et de colonne. */
  private recus = new Map<string, Map<string, Recu>>();
  /** Tailles reçues, par feuille puis par ligne (`id|`) ou par colonne (`|id`) ; gestes déjà faits à la réception. */
  private tailles = new Map<string, Map<string, WeakSet<object>>>();

  private retraits: Retrait[] = [];
  private feuillesRetirees = new Map<string, Pick<FeuilleOmbre, 'lignes' | 'colonnes'>>();

  get vides(): boolean {
    return !this.recus.size && !this.tailles.size;
  }

  /** Formules des saisies remises, telles qu'elles étaient avant les gestes qui les ont récrites. */
  textesGardes(): { ws: string; texte: Texte }[] {
    const remises = [...this.recus.values()].flatMap((recus) =>
      [...recus.values()].flatMap(({ remise }) => remise ?? []),
    );
    return remises.flatMap(({ saisie, recouvert }) =>
      [saisie, recouvert].flatMap(({ wsId: ws, gardes }) => gardes.map((texte) => ({ ws, texte }))),
    );
  }

  private aRecu(wsId: string): boolean {
    return this.recus.has(wsId) || this.tailles.has(wsId);
  }

  vider(): void {
    for (const recus of this.recus.values()) for (const recu of recus.values()) lacher(recu);
    this.recus.clear();
    this.tailles.clear();
    this.retraits = [];
    this.feuillesRetirees.clear();
  }

  /** Lignes ou colonnes `ids` ajoutées ou retirées ici par `gestes` : rendues par Ctrl+Z, elles reviennent sous d'autres ids. */
  suivre(evenement: Structure, ids: string[] | undefined, gestes: readonly object[]): void {
    const { ws } = evenement;
    if (!ids || !this.aRecu(ws)) return;
    const axe = evenement.type.startsWith('lignes') ? 'lignes' : 'colonnes';
    if ('debut' in evenement) {
      const [position, nombre] = [evenement.debut, evenement.fin - evenement.debut + 1];
      this.retraits.push({ geste: gestes[gestes.length - 1], ws, axe, position, nombre, ids });
      return;
    }
    for (let rang = this.retraits.length - 1; rang >= 0; rang -= 1) {
      const retrait = this.retraits[rang];
      const rendu =
        gestes.includes(retrait.geste) &&
        retrait.ws === ws &&
        retrait.axe === axe &&
        retrait.position === evenement.position &&
        retrait.nombre === evenement.nombre;
      if (!rendu) continue;
      this.retraits.splice(rang, 1);
      this.renommer(ws, { [axe]: retrait.ids }, { [axe]: ids });
      return;
    }
  }

  /** Feuille retirée ici ; Ctrl+Z la rend au même nom d'éditeur, avec d'autres lignes et d'autres colonnes. */
  retirer({ wsId, lignes, colonnes }: FeuilleOmbre): void {
    if (this.aRecu(wsId)) this.feuillesRetirees.set(wsId, { lignes: [...lignes], colonnes: [...colonnes] });
  }

  rendre(feuille: FeuilleOmbre): void {
    const retiree = this.feuillesRetirees.get(feuille.wsId);
    if (retiree) this.renommer(feuille.wsId, retiree, feuille);
    this.feuillesRetirees.delete(feuille.wsId);
  }

  private renommer(
    wsId: string,
    anciens: { lignes?: string[]; colonnes?: string[] },
    nouveaux: { lignes?: string[]; colonnes?: string[] },
  ): void {
    const suite = (axe: Axe) => new Map((anciens[axe] ?? []).map((id, rang) => [id, nouveaux[axe]?.[rang] ?? id]));
    const [lignes, colonnes] = [suite('lignes'), suite('colonnes')];
    const renommes = <T>(recus: Map<string, Map<string, T>>) => {
      const siens = [...(recus.get(wsId) ?? [])].map(([id, recu]): [string, T] => {
        const [l, c] = id.split('|');
        return [ident(lignes.get(l) ?? l, colonnes.get(c) ?? c), recu];
      });
      if (siens.length) recus.set(wsId, new Map(siens));
    };
    renommes(this.recus);
    renommes(this.tailles);
  }

  /** Retient ce qu'une écriture de Grolot a changé dans `feuille`, les gestes `points` étant déjà faits. */
  noter(
    win: any,
    feuille: FeuilleOmbre,
    avant: ReadonlyMap<string, CelluleLue>,
    demandees: ReadonlyMap<string, CelluleLue>,
    points: readonly object[],
    origine: Origine | undefined,
  ): void {
    if (!origine || !points.length) return;
    const recus = this.recus.get(feuille.wsId) ?? new Map<string, Recu>();
    const lignes = new Set(feuille.lignes);
    const faits = new WeakSet(points);
    for (const id of demandees.keys()) {
      if (!lignes.has(id.split('|')[0])) continue;
      const [ancienne, montree] = [avant.get(id) ?? VIDE, feuille.cellules.get(id) ?? VIDE];
      const recu = recus.get(id);
      if (origine === 'remise') {
        if (!recu) continue;
        const suivre = (cellule: CelluleLue) => new ContenuSuivi(win, feuille.wsId, cellule);
        recu.remise?.saisie.lacher();
        recu.remise = { saisie: suivre(montree), recouvert: recu.remise?.recouvert ?? suivre(ancienne) };
        continue;
      }
      const parts = PARTS.filter((part) => !PARTS_EGALES[part](ancienne, montree));
      if (!parts.length && !recu?.remise) continue;
      if (recu) lacher(recu);
      if (parts.length) recus.set(id, { points: faits, parts });
      else delete recu?.remise;
    }
    if (recus.size) this.recus.set(feuille.wsId, recus);
  }

  /** Retient les tailles, les masquages et les niveaux de plan que ces opérations ont donnés, `points` étant déjà faits. */
  noterLesTailles(feuilles: FeuilleOmbre[], operations: Operation[], points: readonly object[]): void {
    if (!points.length) return;
    const faits = new WeakSet(points);
    for (const { op, ligne, colonne } of operations) {
      if (op !== 'ligne.modifier' && op !== 'colonne.modifier') continue;
      const feuille = feuilles.find(({ lignes, colonnes }) =>
        op === 'ligne.modifier' ? lignes.includes(ligne) : colonnes.includes(colonne),
      );
      if (!feuille) continue;
      const tailles = this.tailles.get(feuille.wsId) ?? new Map<string, WeakSet<object>>();
      this.tailles.set(feuille.wsId, tailles.set(ident(ligne ?? '', colonne ?? ''), faits));
    }
  }

  /**
   * Avant que l'éditeur défasse ou refasse les gestes `points` : rend de quoi remettre ensuite ce qui a été reçu depuis ;
   * null si le rejeu en emporterait. `gestes` : lignes et colonnes que la copie ne connaît pas encore, à jour à tout
   * moment. `recrite` : annonce une formule reçue que le rejeu a récrite pour qu'elle lise les mêmes cases.
   */
  proteger(
    win: any,
    feuilles: FeuilleOmbre[],
    gestes: Structure[],
    points: any[],
    annuler: boolean,
    recrite: (wsId: string, avant?: string, apres?: string) => void = () => {},
  ): (() => void) | null {
    const depuis = (faits: WeakSet<object>) => points.some((point) => faits.has(point));
    const deplacent = deplacentDesCases(win, points);
    const tailles = this.garderLesTailles(win, feuilles, gestes, depuis);
    const zones: Zone[] = tailles.zones;
    const proteges = feuilles.flatMap((feuille) => {
      const siens = [...(this.recus.get(feuille.wsId) ?? [])].filter(([, recu]) => depuis(recu.points));
      const ids = new Set(siens.map(([id]) => id));
      const avant = this.lire(win, feuille, siens, gestes);
      const cibles = new Map(
        siens.map(([id, { remise }]) => {
          const montree = avant.cellules.get(id) ?? VIDE;
          const place = avant.places.get(id);
          // Remplie par une formule qui n'a pas changé : c'est elle qui dit ce que la case montre.
          const tete = avant.tetes.get(id);
          const contenu = tete && !ids.has(tete) ? { ...montree, ...VIDE, f: undefined } : montree;
          const cible = remise ? remise.recouvert.cellule : contenu;
          if (place && deplacent) {
            const [r1, c1] = place;
            zones.push({ ws: feuille.wsId, r1, c1, r2: r1, c2: c1 });
            if (cible.f) zones.push(...zonesLues(win, feuille.wsId, cible.f));
          }
          return [id, contenu] as const;
        }),
      );
      return siens.length ? [{ feuille, siens, avant, cibles }] : [];
    });
    if (deplacent && emporte(win, points, annuler, zones)) return null;
    const suivis = proteges.map(({ feuille, cibles }) =>
      deplacent
        ? new Map([...cibles].map(([id, cible]) => [id, new ContenuSuivi(win, feuille.wsId, cible)]))
        : new Map([...cibles].map(([id, cellule]) => [id, { cellule, lacher() {} }])),
    );
    return () => {
      if (annuler)
        for (const recus of this.recus.values())
          for (const { remise } of recus.values()) {
            remise?.saisie.revenir(points);
            remise?.recouvert.revenir(points);
          }
      const aEcrire = proteges.flatMap(({ feuille, siens, avant, cibles }, i) => {
        for (const [id, cible] of cibles) recrite(feuille.wsId, cible.f, suivis[i].get(id)?.cellule.f);
        const ecritures = this.aRemettre(
          siens,
          avant,
          this.lire(win, feuille, siens, gestes),
          (id) => suivis[i].get(id)!.cellule,
        );
        for (const suivi of suivis[i].values()) suivi.lacher();
        return ecritures.length ? [{ feuille, ecritures }] : [];
      });
      const aPoser = tailles.changees();
      if (!aEcrire.length && !aPoser.length) return;
      executerSansTrace(win, (builder) => {
        const matricielles = new Matricielles();
        for (const { feuille, ecritures } of aEcrire) {
          const ws = win.Asc.editor.wbModel.getWorksheetById(feuille.wsId);
          for (const { ligne, colonne, cellule } of ecritures) if (cellule.m) viderEtendue(ws, ligne, colonne);
          matricielles.ecrire(win, builder.GetSheet(ws.getName()), feuille.wsId, ecritures);
        }
        matricielles.poser(win);
        for (const poser of aPoser) poser();
      });
    };
  }

  /** Ce que le rejeu a changé dans ces cases, tel qu'il faut le récrire ; `gardee` : contenu à garder dans une case. */
  private aRemettre(siens: Recue[], avant: Lecture, apres: Lecture, gardee: (id: string) => CelluleLue): Ecriture[] {
    const ecritures = new Map<string, Ecriture>();
    const ecrire = (id: string, cible: CelluleLue, parts: Part[]) => {
      const [ligne, colonne] = apres.places.get(id) ?? [-1, -1];
      if (ligne < 0 || colonne < 0 || !parts.length) return;
      ecritures.set(id, { ligne, colonne, cellule: composer(apres.cellules.get(id) ?? VIDE, cible, parts) });
    };
    for (const [id, { parts, remise }] of siens) {
      const montree = apres.cellules.get(id) ?? VIDE;
      const [cible, saisie] = [remise?.recouvert.cellule ?? gardee(id), remise?.saisie.cellule];
      const tete = remise ? undefined : avant.tetes.get(id);
      const egale = (part: Part) => {
        if (saisie && PARTS_EGALES[part](montree, saisie)) return true;
        // Vidée par un autre, elle laisse sa place à la formule que le rejeu y étend.
        if (part === 'contenu' && !cible.f && !cible.v && apres.tetes.has(id)) return true;
        // Encore remplie par une formule posée ailleurs, ou qu'elle remplissait et ne remplit plus.
        if (part === 'contenu' && tete) return cible.f ? apres.tetes.get(id) === tete : !montree.v;
        // Une note rendue par le rejeu a pu s'ajouter à celle remise avant lui : la reposer n'en laisse qu'une.
        return !(part === 'note' && cible.n) && PARTS_EGALES[part](montree, cible);
      };
      const changees = parts.filter((part) => !egale(part));
      const suit = tete !== undefined && Boolean(cible.f) && changees.includes('contenu');
      // Une case remplie n'est pas une saisie : elle laisse sa place, où que le rejeu l'ait mise, et sa formule la remplit.
      ecrire(id, suit ? { ...cible, ...VIDE, f: undefined, m: undefined } : cible, changees);
      if (suit && !ecritures.has(tete)) ecrire(tete, gardee(tete), ['contenu']);
    }
    return [...ecritures.values()];
  }

  /** Tailles reçues depuis ces gestes, relevées avant le rejeu ; `changees` rend ensuite de quoi reposer les autres. */
  private garderLesTailles(
    win: any,
    feuilles: FeuilleOmbre[],
    gestes: Structure[],
    depuis: (faits: WeakSet<object>) => boolean,
  ): { zones: Zone[]; changees: () => (() => void)[] } {
    const relever = () => {
      const relevees = new Map<string, { ws: any; wsId: string; axe: Axe; rang: number; taille: Taille }>();
      for (const feuille of feuilles) {
        const siennes = [...(this.tailles.get(feuille.wsId) ?? [])].filter(([, faits]) => depuis(faits));
        const ws = siennes.length && win.Asc.editor.wbModel.getWorksheetById(feuille.wsId);
        if (!ws) continue;
        const rangs = rangsDe(feuille);
        for (const [id] of siennes) {
          const [axe, place] = id.startsWith('|') ? (['colonnes', 1] as const) : (['lignes', 0] as const);
          const rang = placeApres(rangs[place].get(id.split('|')[place]) ?? -1, feuille.wsId, axe, gestes);
          const { wsId } = feuille;
          if (rang >= 0) relevees.set(`${wsId}|${id}`, { ws, wsId, axe, rang, taille: lireTaille(ws, axe, rang) });
        }
      }
      return relevees;
    };
    const avant = relever();
    const { gc_nMaxRow0: r2, gc_nMaxCol0: c2 } = win.AscCommon;
    return {
      zones: [...avant.values()].map(({ wsId: ws, axe, rang }) =>
        axe === 'lignes' ? { ws, r1: rang, r2: rang, c1: 0, c2 } : { ws, r1: 0, r2, c1: rang, c2: rang },
      ),
      changees: () =>
        [...(avant.size ? relever() : [])].flatMap(([id, { ws, axe, rang, taille: montree }]) => {
          const voulue = avant.get(id)?.taille;
          if (!voulue || JSON.stringify(voulue) === JSON.stringify(montree)) return [];
          return [() => poserLaTaille(win, ws, axe, rang, voulue, montree)];
        }),
    };
  }

  /** Place et contenu de ces cases à l'écran. */
  private lire(win: any, feuille: FeuilleOmbre, siens: Recue[], gestes: Structure[]): Lecture {
    const lecture: Lecture = { places: new Map(), cellules: new Map(), tetes: new Map() };
    const ws = siens.length && win.Asc.editor.wbModel.getWorksheetById(feuille.wsId);
    if (!ws) return lecture;
    const { places, cellules, tetes } = lecture;
    const [lignes, colonnes] = rangsDe(feuille);
    for (const [id] of siens) {
      const [l, c] = id.split('|');
      const ligne = placeApres(lignes.get(l) ?? -1, feuille.wsId, 'lignes', gestes);
      const colonne = placeApres(colonnes.get(c) ?? -1, feuille.wsId, 'colonnes', gestes);
      if (ligne >= 0 && colonne >= 0) places.set(id, [ligne, colonne]);
    }
    const lues = lireCases(
      ws,
      [...places.values()].map(([ligne, colonne]) => cle(ligne, colonne)),
    );
    const parPlace = new Map([...places].map(([id, place]) => [cle(...place), id]));
    for (const [id, place] of places) {
      const lue = lues.get(cle(...place));
      if (lue) cellules.set(id, lue);
      const tete = lue?.f && !lue.m ? teteDe(ws, ...place) : null;
      if (tete) tetes.set(id, parPlace.get(cle(...tete)) ?? cle(...tete));
    }
    return lecture;
  }
}
