// Cases et plages que lit une formule en anglais, d'après son texte, et ce que devient chacune quand l'éditeur récrit la
// formule : lignes et colonnes insérées ou retirées, feuille renommée.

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
 * Cases qui montrent `#REF!` parce qu'une formule a perdu les siennes : elle-même, ou une de celles qu'elle lit. Les autres
 * lisent ce que seul le fichier absent contient.
 */
export function referencesPerdues(feuilles: FeuilleOmbre[]): (feuille: FeuilleOmbre, id: string) => boolean {
  const enErreur = new Map<FeuilleOmbre, { id: string; ligne: number; colonne: number; f: string }[]>();
  const siennes = (feuille: FeuilleOmbre) => {
    let cases = enErreur.get(feuille);
    if (!cases) {
      const [lignes, colonnes] = [feuille.lignes, feuille.colonnes].map(
        (l) => new Map(l.map((id, rang) => [id, rang])),
      );
      cases = [...feuille.cellules].flatMap(([id, { f, v }]) => {
        if (!f || v !== REFERENCE_PERDUE) return [];
        const [ligne, colonne] = id.split('|');
        return [{ id, ligne: lignes.get(ligne) ?? -1, colonne: colonnes.get(colonne) ?? -1, f }];
      });
      enErreur.set(feuille, cases);
    }
    return cases;
  };
  const vues = new Map<string, boolean>();
  const perdue = (feuille: FeuilleOmbre, id: string): boolean => {
    const cle = `${feuille.id}|${id}`;
    const connue = vues.get(cle);
    if (connue !== undefined) return connue;
    // Une boucle ne se justifie pas elle-même.
    vues.set(cle, false);
    const f = siennes(feuille).find((cellule) => cellule.id === id)?.f ?? '';
    const trouvee =
      f.replace(TEXTE, '').includes(REFERENCE_PERDUE) ||
      referencesDe(f).some(({ feuille: nom, l1 = 0, c1 = 0, l2 = Infinity, c2 = Infinity }) => {
        const lue = nom ? feuilles.find((autre) => autre.nom.toLowerCase() === nom.toLowerCase()) : feuille;
        return (
          lue !== undefined &&
          siennes(lue).some(
            ({ id: autre, ligne: l, colonne: c }) => l1 <= l && l <= l2 && c1 <= c && c <= c2 && perdue(lue, autre),
          )
        );
      });
    vues.set(cle, trouvee);
    return trouvee;
  };
  return perdue;
}

type Morceaux = { textes: string[]; references: (Lue | null)[] };
/** Référence, et ses bornes figées (`$`), que l'éditeur ne change jamais. */
type Lue = Reference & { figees: string };

const PERDUE = /(?:(?:'(?:[^']|'')*'|[\p{L}\p{N}_.]+)!)?#REF!(?::#REF!)?/giu;

/** Formule coupée à ses références : le texte entre elles, et chacune à sa place ; vide pour une référence perdue. */
function couper(formule: string): Morceaux {
  const { textes, references }: Morceaux = { textes: [''], references: [] };
  const ajouter = (texte: string) => (textes[textes.length - 1] += texte);
  let lu = 0;
  const motif = new RegExp(`${PERDUE.source}|${LUE.source}`, 'giu');
  for (const { 0: texte, index } of formule.matchAll(motif)) {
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

  private deplacee(lue: Lue, wsId: string): Lue | null {
    const suivie = { ...lue };
    for (const geste of this.gestes) {
      if (geste.ws !== wsId) continue;
      const [debut, fin] = geste.type.startsWith('lignes') ? (['l1', 'l2'] as const) : (['c1', 'c2'] as const);
      const bornes = [suivie[debut], suivie[fin]] as const;
      if (bornes[0] === undefined || bornes[1] === undefined) continue;
      const places = deplacer([bornes[0], bornes[1]], geste);
      if (!places) return null;
      [suivie[debut], suivie[fin]] = places;
    }
    return suivie;
  }
}
