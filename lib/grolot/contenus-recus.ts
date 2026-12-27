// Ce qu'un autre a écrit dans une case depuis un geste d'ici. Défaire ou refaire ce geste rendrait à la case ce qu'elle
// avait alors, et ce contenu partirait comme une saisie : l'autre perdrait le sien. La case garde donc ce qu'elle a reçu,
// et un geste qui l'emporterait avec sa ligne, sa colonne ou sa feuille ne se défait plus.

import { ecrireCellules, executerSansTrace, lireCases, type CelluleLue, type Ecriture } from './editeur';
import { poserMatricielles } from './matrices';
import { ident, PARTS_EGALES, type FeuilleOmbre, type Structure } from './ombre';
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
  remise?: { saisie: CelluleLue; recouvert: CelluleLue };
};

/** Place d'une ligne ou d'une colonne après ces gestes ; -1 une fois retirée. */
function placeApres(rang: number, wsId: string, axe: 'lignes' | 'colonnes', gestes: Structure[]): number {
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
  axe: 'lignes' | 'colonnes';
  position: number;
  nombre: number;
  ids: string[];
};

type Plage = { r1: number; c1: number; r2: number; c2: number };
const dans = ([ligne, colonne]: [number, number], { r1, c1, r2, c2 }: Plage) =>
  r1 <= ligne && ligne <= r2 && c1 <= colonne && colonne <= c2;

export class ContenusRecus {
  /** Par feuille de l'éditeur, puis par identifiants de ligne et de colonne. */
  private recus = new Map<string, Map<string, Recu>>();

  private retraits: Retrait[] = [];
  private feuillesRetirees = new Map<string, Pick<FeuilleOmbre, 'lignes' | 'colonnes'>>();

  get vides(): boolean {
    return !this.recus.size;
  }

  vider(): void {
    this.recus.clear();
    this.retraits = [];
    this.feuillesRetirees.clear();
  }

  /** Lignes ou colonnes `ids` ajoutées ou retirées ici par `gestes` : rendues par Ctrl+Z, elles reviennent sous d'autres ids. */
  suivre(evenement: Structure, ids: string[] | undefined, gestes: readonly object[]): void {
    const { ws } = evenement;
    if (!ids || !this.recus.has(ws)) return;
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
    if (this.recus.has(wsId)) this.feuillesRetirees.set(wsId, { lignes: [...lignes], colonnes: [...colonnes] });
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
    const suite = (axe: 'lignes' | 'colonnes') =>
      new Map((anciens[axe] ?? []).map((id, rang) => [id, nouveaux[axe]?.[rang] ?? id]));
    const [lignes, colonnes] = [suite('lignes'), suite('colonnes')];
    const recus = [...(this.recus.get(wsId) ?? [])].map(([id, recu]): [string, Recu] => {
      const [l, c] = id.split('|');
      return [ident(lignes.get(l) ?? l, colonnes.get(c) ?? c), recu];
    });
    this.recus.set(wsId, new Map(recus));
  }

  /** Retient ce qu'une écriture de Grolot a changé dans `feuille`, les gestes `points` étant déjà faits. */
  noter(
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
        if (recu) recu.remise = { saisie: montree, recouvert: recu.remise?.recouvert ?? ancienne };
        continue;
      }
      const parts = PARTS.filter((part) => !PARTS_EGALES[part](ancienne, montree));
      if (parts.length) recus.set(id, { points: faits, parts });
      else if (recu) delete recu.remise;
    }
    if (recus.size) this.recus.set(feuille.wsId, recus);
  }

  /**
   * Avant que l'éditeur défasse ou refasse les gestes `points` : rend de quoi remettre ensuite les contenus reçus depuis ;
   * null si l'un d'eux serait emporté. `gestes` : lignes et colonnes que la copie ne connaît pas encore, à jour à tout moment.
   */
  proteger(
    win: any,
    feuilles: FeuilleOmbre[],
    gestes: Structure[],
    points: any[],
    annuler: boolean,
  ): (() => void) | null {
    const proteges = feuilles.flatMap((feuille) => {
      const siens = [...(this.recus.get(feuille.wsId) ?? [])].filter(([, recu]) =>
        points.some((p) => recu.points.has(p)),
      );
      return siens.length ? [{ feuille, siens, lire: () => this.lire(win, feuille, siens, gestes) }] : [];
    });
    if (!proteges.length) return () => {};
    const avant = proteges.map(({ lire }) => lire());
    if (proteges.some(({ feuille }, i) => emporte(win, points, annuler, feuille.wsId, [...avant[i].places.values()])))
      return null;
    return () => {
      const aEcrire = proteges.flatMap(({ feuille, siens, lire }, i) => {
        const apres = lire();
        const ecritures = siens.flatMap(([id, { parts, remise }]): Ecriture[] => {
          const [ligne, colonne] = apres.places.get(id) ?? [-1, -1];
          if (ligne < 0 || colonne < 0) return [];
          const [montree, precedente] = [apres.cellules.get(id) ?? VIDE, avant[i].cellules.get(id) ?? VIDE];
          const cible = remise?.recouvert ?? precedente;
          const changees = parts.filter(
            (part) => !PARTS_EGALES[part](montree, cible) && !(remise && PARTS_EGALES[part](montree, remise.saisie)),
          );
          return changees.length ? [{ ligne, colonne, cellule: composer(montree, cible, changees) }] : [];
        });
        const ws = win.Asc.editor.wbModel.getWorksheetById(feuille.wsId);
        return ecritures.length && ws ? [{ ws, ecritures }] : [];
      });
      if (aEcrire.length)
        executerSansTrace(win, (builder) => {
          const matricielles = aEcrire.flatMap(({ ws, ecritures }) =>
            ecrireCellules(win, ws, builder.GetSheet(ws.getName()), ecritures).map((ecriture) => ({ ws, ...ecriture })),
          );
          poserMatricielles(win, matricielles);
        });
    };
  }

  /** Place et contenu de ces cases à l'écran. */
  private lire(win: any, feuille: FeuilleOmbre, siens: [string, Recu][], gestes: Structure[]) {
    const [lignes, colonnes] = [feuille.lignes, feuille.colonnes].map((l) => new Map(l.map((id, rang) => [id, rang])));
    const places = new Map<string, [number, number]>();
    const cellules = new Map<string, CelluleLue>();
    const ws = win.Asc.editor.wbModel.getWorksheetById(feuille.wsId);
    for (const [id] of siens) {
      const [l, c] = id.split('|');
      const ligne = placeApres(lignes.get(l) ?? -1, feuille.wsId, 'lignes', gestes);
      const colonne = placeApres(colonnes.get(c) ?? -1, feuille.wsId, 'colonnes', gestes);
      if (ws && ligne >= 0 && colonne >= 0) places.set(id, [ligne, colonne]);
    }
    const lues = ws
      ? lireCases(
          ws,
          [...places.values()].map((place) => place.join(':')),
        )
      : new Map();
    for (const [id, place] of places) {
      const lue = lues.get(place.join(':'));
      if (lue) cellules.set(id, lue);
    }
    return { places, cellules };
  }
}

/** Défaits ou refaits, ces gestes retirent-ils ou déplacent-ils une de ces cases de la feuille ? */
export function emporte(win: any, points: any[], annuler: boolean, wsId: string, places: [number, number][]): boolean {
  const { AscCH: types, AscCommonExcel } = win;
  const { g_oUndoRedoWorksheet: feuille, g_oUndoRedoWorkbook: classeur } = AscCommonExcel;
  const [ajout, retrait] = annuler ? ['Add', 'Remove'] : ['Remove', 'Add'];
  const axes = [
    {
      axe: 'lignes',
      part: types[`historyitem_Worksheet_${ajout}Rows`],
      vient: types[`historyitem_Worksheet_${retrait}Rows`],
    },
    {
      axe: 'colonnes',
      part: types[`historyitem_Worksheet_${ajout}Cols`],
      vient: types[`historyitem_Worksheet_${retrait}Cols`],
    },
  ] as const;
  const mouvements = ['Sort', 'ShiftCellsLeft', 'ShiftCellsRight', 'ShiftCellsTop', 'ShiftCellsBottom'].map(
    (nom) => types[`historyitem_Worksheet_${nom}`],
  );
  const items = points.flatMap(({ Items }) => (annuler ? [...Items].reverse() : Items));
  const suivies = places.map((place) => [...place] as [number, number]);
  for (const { Class: classe, Type: type, Data: donnees, SheetId, Range: plage } of items) {
    if (
      classe === classeur &&
      type === types[`historyitem_Workbook_Sheet${ajout}`] &&
      String(donnees?.sheetid ?? donnees?.sheetId) === wsId
    )
      return true;
    if (classe !== feuille) continue;
    const ici = String(SheetId) === wsId;
    if (type === types.historyitem_Worksheet_MoveRange) {
      const zones = [
        ...(ici ? [donnees.from] : []),
        ...(String(donnees.sheetIdTo ?? SheetId) === wsId ? [donnees.to] : []),
      ];
      if (suivies.some((place) => zones.some((zone) => dans(place, zone)))) return true;
    }
    if (!ici) continue;
    // Un tri déclare des lignes entières ; ses cases sont dans ses données.
    if (mouvements.includes(type) && suivies.some((place) => dans(place, donnees.bbox ?? plage))) return true;
    for (const { axe, part, vient } of axes) {
      if (type !== part && type !== vient) continue;
      const { from: debut, to: fin } = donnees;
      const geste: Structure =
        type === part
          ? { type: `${axe}-`, ws: wsId, debut, fin }
          : { type: `${axe}+`, ws: wsId, position: debut, nombre: fin - debut + 1 };
      const rang = axe === 'lignes' ? 0 : 1;
      for (const place of suivies) {
        const suivie = deplacer([place[rang], place[rang]], geste);
        if (!suivie) return true;
        [place[rang]] = suivie;
      }
    }
  }
  return false;
}
