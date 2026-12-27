// Cases et plages que lit une formule en anglais, d'après son texte, et ce que devient chacune quand l'éditeur récrit la
// formule : lignes et colonnes insérées ou retirées, feuille renommée.

import { memeFormuleDecalee } from './formules';
import type { FeuilleOmbre } from './ombre';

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

type Reperes = Pick<FeuilleOmbre, 'id' | 'nom' | 'lignes' | 'colonnes'>;

const parNom = (feuilles: Reperes[]) => new Map(feuilles.map((feuille) => [feuille.nom.toLowerCase(), feuille]));

/**
 * Lignes, colonnes et noms des feuilles avant les gestes de l'utilisateur : de quoi reconnaître une formule que l'éditeur a
 * récrite pour les suivre, et non l'utilisateur pour lire une autre case.
 */
export class Reecriture {
  private avant: Map<string, Reperes>;
  private rangs = new Map<string[], Map<string, number>>();

  /** `feuilles` : celles de la copie, qui suivent ensuite les gestes. */
  constructor(private feuilles: Reperes[]) {
    this.avant = parNom(
      feuilles.map(({ id, nom, lignes, colonnes }) => ({ id, nom, lignes: [...lignes], colonnes: [...colonnes] })),
    );
  }

  /** `apres` est-elle `avant`, récrite pour lire les mêmes cases ? Les deux sont dans la feuille `ici`. */
  suit(avant: string, apres: string, ici: string): boolean {
    if (!memeFormuleDecalee(avant, apres)) return apres.includes(REFERENCE_PERDUE);
    const recrites = referencesDe(apres);
    const apresLeGeste = parNom(this.feuilles);
    const parId = (id: string) => (feuille: Reperes) => feuille.id === id;
    return referencesDe(avant).every((lue, rang) => {
      const recrite = recrites[rang];
      const depart = lue.feuille
        ? this.avant.get(lue.feuille.toLowerCase())
        : [...this.avant.values()].find(parId(ici));
      const nommee = recrite?.feuille
        ? apresLeGeste.get(recrite.feuille.toLowerCase())
        : this.feuilles.find(parId(ici));
      if (!recrite || !depart || !nommee) return true;
      return (
        depart.id === nommee.id &&
        this.suivi(depart.lignes, nommee.lignes, lue.l1, recrite.l1) &&
        this.suivi(depart.lignes, nommee.lignes, lue.l2, recrite.l2) &&
        this.suivi(depart.colonnes, nommee.colonnes, lue.c1, recrite.c1) &&
        this.suivi(depart.colonnes, nommee.colonnes, lue.c2, recrite.c2)
      );
    });
  }

  /** La borne vise-t-elle toujours la même ligne ? Retirée, ou au-delà de la copie, elle ne dit rien. */
  private suivi(depart: string[], arrivee: string[], lue?: number, recrite?: number): boolean {
    if (lue === undefined || depart[lue] === undefined) return true;
    let rangs = this.rangs.get(arrivee);
    if (!rangs) this.rangs.set(arrivee, (rangs = new Map(arrivee.map((ident, rang) => [ident, rang]))));
    const rang = rangs.get(depart[lue]);
    return rang === undefined || rang === recrite;
  }
}
