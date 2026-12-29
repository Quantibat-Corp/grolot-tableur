// Cases et plages que lit une formule en anglais, d'après son texte, et ce que devient chacune quand l'éditeur récrit la
// formule : lignes et colonnes insérées ou retirées, feuille renommée.

import { MAX_COLONNES, MAX_LIGNES } from './grille';
import type { FeuilleOmbre, Structure } from './ombre';
import { Recritures } from './recritures';

export const REFERENCE_PERDUE = '#REF!';

/** Plage lue, bornes comptées depuis 0 ; une borne absente ne limite pas (`A:A`, `3:3`). Sans nom, la feuille d'ici. */
export type Reference = { feuille?: string; l1?: number; c1?: number; l2?: number; c2?: number };

/** Texte entre guillemets, ou plage avec sa feuille. Un nom de fonction (`LOG10(`) et un autre classeur n'en sont pas. */
const LUE =
  /"[^"]*"|(?<![\p{L}\p{N}_.$'!\]:])(?:('(?:[^']|'')*'|[\p{L}\p{N}_.]+)!)?(?:\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?|\$?([A-Z]{1,3}):\$?([A-Z]{1,3})|\$?(\d+):\$?(\d+))(?![\p{L}\p{N}_.!(])/giu;

const TEXTE = /"[^"]*"/g;

const ligne = (texte?: string) => (texte ? Number(texte) - 1 : undefined);
const colonne = (texte?: string) =>
  texte ? [...texte.toUpperCase()].reduce((rang, lettre) => rang * 26 + lettre.charCodeAt(0) - 64, 0) - 1 : undefined;

export function referencesDe(formule: string): Reference[] {
  return [...formule.matchAll(LUE)].flatMap(([texte, nom, c1, l1, c2, l2, ca, cb, la, lb]) => {
    if (texte.startsWith('"')) return [];
    const feuille = nom?.startsWith("'") ? nom.slice(1, -1).replace(/''/g, "'") : nom;
    return {
      feuille,
      l1: ligne(l1 ?? la),
      c1: colonne(c1 ?? ca),
      l2: ligne(l2 ?? l1 ?? lb),
      c2: colonne(c2 ?? c1 ?? cb),
    };
  });
}

/**
 * Cases qui montrent `erreur` à bon droit : celles qui en sont l'`origine`, et celles qui en lisent une, de proche en proche.
 * Les autres lisent ce que ce poste ne connaît pas.
 */
export function erreursDues(
  feuilles: FeuilleOmbre[],
  erreur: string,
  origine: (feuille: FeuilleOmbre, id: string, formule: string) => boolean,
): (feuille: FeuilleOmbre, id: string) => boolean {
  type EnErreur = { ligne: number; colonne: number; f: string; origine: boolean };
  const enErreur = new Map<FeuilleOmbre, Map<string, EnErreur>>();
  let aucune = true;
  for (const feuille of feuilles) {
    const [lignes, colonnes] = [feuille.lignes, feuille.colonnes].map((l) => new Map(l.map((id, rang) => [id, rang])));
    const cases = new Map<string, EnErreur>();
    for (const [id, { f, v }] of feuille.cellules) {
      if (!f || v !== erreur) continue;
      const [ligne, colonne] = id.split('|');
      const cause = origine(feuille, id, f);
      aucune &&= !cause;
      cases.set(id, { ligne: lignes.get(ligne) ?? -1, colonne: colonnes.get(colonne) ?? -1, f, origine: cause });
    }
    enErreur.set(feuille, cases);
  }
  if (aucune) return () => false;
  const vues = new Map<string, boolean>();
  const due = (feuille: FeuilleOmbre, id: string): boolean => {
    const cle = `${feuille.id}|${id}`;
    const connue = vues.get(cle);
    if (connue !== undefined) return connue;
    // Une boucle ne se justifie pas elle-même.
    vues.set(cle, false);
    const montree = enErreur.get(feuille)?.get(id);
    const trouvee =
      montree !== undefined &&
      (montree.origine ||
        referencesDe(montree.f).some(({ feuille: nom, l1 = 0, c1 = 0, l2 = Infinity, c2 = Infinity }) => {
          const lue = nom ? feuilles.find((autre) => autre.nom.toLowerCase() === nom.toLowerCase()) : feuille;
          for (const [autre, { ligne: l, colonne: c }] of (lue && enErreur.get(lue)) ?? [])
            if (l1 <= l && l <= l2 && c1 <= c && c <= c2 && due(lue!, autre)) return true;
          return false;
        }));
    vues.set(cle, trouvee);
    return trouvee;
  };
  return due;
}

/** La formule a perdu une de ses cases : `#REF!` est écrit dans son texte. */
export const aPerduSesCases = (formule: string): boolean => formule.replace(TEXTE, '').includes(REFERENCE_PERDUE);

type Morceaux = { textes: string[]; references: (Lue | null)[] };
/** Référence, et ses bornes figées (`$`), que l'éditeur ne change jamais. */
type Lue = Reference & { figees: string };

const PERDUE = /(?:(?:'(?:[^']|'')*'|[\p{L}\p{N}_.]+)!)?#REF!(?::#REF!)?/giu;
const LUE_OU_PERDUE = new RegExp(`${PERDUE.source}|${LUE.source}`, 'giu');

/** Formule coupée à ses références : le texte entre elles, et chacune à sa place ; vide pour une référence perdue. */
function couper(formule: string): Morceaux {
  const { textes, references }: Morceaux = { textes: [''], references: [] };
  const ajouter = (texte: string) => (textes[textes.length - 1] += texte);
  let lu = 0;
  for (const { 0: texte, index } of formule.matchAll(LUE_OU_PERDUE)) {
    ajouter(formule.slice(lu, index).toUpperCase());
    lu = index + texte.length;
    if (texte.startsWith('"')) {
      ajouter(texte);
      continue;
    }
    references.push(texte.toUpperCase().endsWith(REFERENCE_PERDUE) ? null : lire(texte));
    textes.push('');
  }
  ajouter(formule.slice(lu).toUpperCase());
  return { textes, references };
}

/** Référence dans le sens de la feuille : `B3:A1` lit `A1:B3`. */
function lire(texte: string): Lue {
  let [{ feuille, l1, c1, l2, c2 }] = referencesDe(texte);
  const [debut, fin = debut] = texte.slice(texte.lastIndexOf('!') + 1).split(':');
  const [lignes, colonnes] = [/\$\d/, /\$[A-Z]/i].map((figee) => [figee.test(debut), figee.test(fin)]);
  if (l1 !== undefined && l2 !== undefined && l1 > l2) {
    [l1, l2] = [l2, l1];
    lignes.reverse();
  }
  if (c1 !== undefined && c2 !== undefined && c1 > c2) {
    [c1, c2] = [c2, c1];
    colonnes.reverse();
  }
  return { feuille, l1, c1, l2, c2, figees: [...lignes, ...colonnes].join() };
}

/** Une formule qui lit les mêmes cases d'où qu'on la pose : toutes ses références sont figées (`$B$2`), aucune n'est perdue. */
export const litDesCasesFigees = (formule: string): boolean =>
  couper(formule).references.every(
    (lue) =>
      lue !== null &&
      (lue.l1 === undefined || lue.figees.startsWith('true,true')) &&
      (lue.c1 === undefined || lue.figees.endsWith('true,true')),
  );

/** `apres` est-elle `avant`, à d'autres cases lues près ? Aucune n'y est perdue. */
export function referencesRecrites(avant: string, apres: string): boolean {
  const [ancienne, recrite] = [couper(avant), couper(apres)];
  return (
    ancienne.textes.join('\0') === recrite.textes.join('\0') &&
    [...ancienne.references, ...recrite.references].every((lue) => lue !== null)
  );
}

/** Bornes après une insertion ou un retrait ; rien quand tout ce qu'elles couvrent est retiré. */
export function deplacer([debut, fin]: [number, number], geste: Structure): [number, number] | null {
  if ('position' in geste) {
    const { position, nombre } = geste;
    return [debut + (debut >= position ? nombre : 0), fin + (fin >= position ? nombre : 0)];
  }
  const nombre = geste.fin - geste.debut + 1;
  if (geste.debut <= debut && fin <= geste.fin) return null;
  const suivre = (borne: number, retiree: number) =>
    borne > geste.fin ? borne - nombre : borne >= geste.debut ? retiree : borne;
  return [suivre(debut, geste.debut), suivre(fin, geste.debut - 1)];
}

const cleDe = (feuille: string, { l1, c1, l2, c2, figees }: Lue) => [feuille, l1, c1, l2, c2, figees].join('|');

type Reperes = Pick<FeuilleOmbre, 'id' | 'wsId' | 'nom'>;

/**
 * De quoi reconnaître une formule que l'éditeur a récrite pour suivre les cases qu'elle lit, et non l'utilisateur pour en
 * lire d'autres : ce que le moteur en a relevé et, pour les formules qu'il décale en bloc sans le dire (formules partagées
 * d'un fichier), les gestes sur les lignes, les colonnes et les feuilles.
 */
export class Reecriture {
  /** Feuille que nommait chaque nom avant ces gestes. */
  private avant: Map<string, Reperes>;
  private premiereLigne: number | undefined;

  /** `feuilles` : celles de la copie, qui prennent ensuite les nouveaux noms ; `gestes`, dans l'ordre. */
  constructor(
    private feuilles: Reperes[],
    private gestes: Structure[],
    private relevees = new Recritures(),
  ) {
    this.avant = new Map(feuilles.map(({ id, wsId, nom }) => [nom.toLowerCase(), { id, wsId, nom }]));
  }

  /** `apres` est-elle `avant`, récrite pour lire les mêmes cases ? Les deux sont dans la feuille `ici`. */
  suit(avant: string, apres: string, ici: string): boolean {
    const wsId = this.feuilles.find(({ id }) => id === ici)?.wsId;
    if (wsId && this.relevees.menent(wsId, avant, apres)) return true;
    const [ancienne, recrite] = [couper(avant), couper(apres)];
    return (
      ancienne.textes.join('\0') === recrite.textes.join('\0') &&
      ancienne.references.every((lue, rang) => this.attendue(lue, ici) === this.lieu(recrite.references[rang], ici))
    );
  }

  /**
   * `formule`, restée la même ici, en devient-elle une autre chez qui rejoue ces gestes ? Une ligne, une colonne ou une
   * feuille retirée puis rendue du même envoi y laisse `#REF!`, ou un total sans sa dernière ligne.
   */
  differeAilleurs(formule: string, ici: string): boolean {
    if (this.auDessus(formule)) return false;
    return couper(formule).references.some((lue) => this.attendue(lue, ici) !== this.lieu(lue, ici));
  }

  /** Ces deux formules lisent-elles les mêmes cases, une fois ces gestes faits ? Aucune n'y est perdue. */
  memesCases(une: string, autre: string, ici: string): boolean {
    const [a, b] = [couper(une), couper(autre)];
    return (
      a.textes.join('\0') === b.textes.join('\0') &&
      a.references.every((lue, rang) => {
        const suivie = this.attendue(lue, ici);
        return suivie !== null && suivie === this.attendue(b.references[rang], ici);
      })
    );
  }

  /** Aucun nombre de la formule n'atteint la première ligne touchée : elle ne lit rien de ce que ces gestes déplacent. */
  private auDessus(formule: string): boolean {
    this.premiereLigne ??= this.lirePremiereLigne();
    return (
      this.premiereLigne > 0 && !formule.match(/\d+/g)?.some((nombre) => Number(nombre) > (this.premiereLigne ?? 0))
    );
  }

  /** Lignes que ces gestes laissent en place en haut des feuilles : aucune si une colonne ou une feuille a bougé. */
  private lirePremiereLigne(): number {
    if (this.feuilles.some(({ id, nom }) => this.avant.get(nom.toLowerCase())?.id !== id)) return 0;
    const debuts = this.gestes.map((geste) => {
      if (!geste.type.startsWith('lignes')) return 0;
      return 'position' in geste ? geste.position : geste.debut;
    });
    return Math.min(...debuts);
  }

  /** Cases que doit lire maintenant une référence d'avant les gestes ; rien quand elles sont retirées. */
  private attendue(lue: Lue | null, ici: string): string | null {
    if (!lue) return null;
    const { feuille: nom } = lue;
    const depart = nom === undefined ? this.feuilles.find(({ id }) => id === ici) : this.avant.get(nom.toLowerCase());
    if (!depart) return this.lieu(lue, ici);
    if (!this.feuilles.some(({ id }) => id === depart.id)) return null;
    const suivie = this.deplacee(lue, depart.wsId);
    return suivie && cleDe(depart.id, suivie);
  }

  /** Cases que lit une référence, d'après les noms des feuilles d'après les gestes. */
  private lieu(lue: Lue | null, ici: string): string | null {
    if (!lue) return null;
    const nom = lue.feuille?.toLowerCase();
    const feuille = this.feuilles.find((presente) => presente.nom.toLowerCase() === nom);
    return cleDe(nom === undefined ? ici : (feuille?.id ?? `?${nom}`), lue);
  }

  /** Une plage qui finit au bout de la feuille y reste ; une case poussée au-delà est perdue. */
  private deplacee(lue: Lue, wsId: string): Lue | null {
    const suivie = { ...lue };
    for (const geste of this.gestes) {
      if (geste.ws !== wsId) continue;
      const lignes = geste.type.startsWith('lignes');
      const [debut, fin] = lignes ? (['l1', 'l2'] as const) : (['c1', 'c2'] as const);
      const bout = (lignes ? MAX_LIGNES : MAX_COLONNES) - 1;
      const bornes = [suivie[debut], suivie[fin]] as const;
      if (bornes[0] === undefined || bornes[1] === undefined) continue;
      const places = deplacer([bornes[0], bornes[1]], geste);
      if (!places || places[0] > bout) return null;
      [suivie[debut], suivie[fin]] = [places[0], bornes[1] >= bout ? bout : Math.min(places[1], bout)];
    }
    return suivie;
  }
}
