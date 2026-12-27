// Noms des feuilles : chacun est unique chez Grolot, sans tenir compte de la casse, et les formules les citent.

import type { FeuilleOmbre, Operation } from './ombre';

/** Nom le plus long d'une feuille. */
const NOM_MAX = 31;

export const memeNom = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** Premier numéro libre pour un nom déjà pris, comme Grolot le donne en enregistrant la feuille. */
export function nomNumerote(nom: string, pris: (nom: string) => boolean): string {
  for (let numero = 2; ; numero += 1) {
    const suffixe = ` (${numero})`;
    // Un emoji coupé en deux n'est pas un nom que Grolot enregistre.
    const libre = nom.slice(0, NOM_MAX - suffixe.length).replace(/[\uD800-\uDBFF]$/, '') + suffixe;
    if (!pris(libre)) return libre;
  }
}

/**
 * Renommages qui amènent la copie aux noms montrés (`montres`, par feuille de l'éditeur). Grolot refuse un nom encore
 * porté : une feuille prend le sien une fois libéré, et deux feuilles qui les échangent passent par un nom provisoire.
 */
export function renommages(feuilles: FeuilleOmbre[], montres: ReadonlyMap<string, string>): Operation[] {
  const ops: Operation[] = [];
  const voulu = (feuille: FeuilleOmbre) => montres.get(feuille.wsId) ?? feuille.nom;
  const porte = (nom: string, sauf?: FeuilleOmbre) => feuilles.some((f) => f !== sauf && memeNom(f.nom, nom));
  for (;;) {
    const restantes = feuilles.filter((feuille) => voulu(feuille) !== feuille.nom);
    if (!restantes.length) return ops;
    const libre = restantes.find((feuille) => !porte(voulu(feuille), feuille));
    const feuille = libre ?? restantes[0];
    const pris = (nom: string) => porte(nom) || [...montres.values()].some((montre) => memeNom(montre, nom));
    feuille.nom = libre ? voulu(feuille) : nomNumerote(feuille.nom, pris);
    ops.push({ op: 'feuille.modifier', feuille: feuille.id, nom: feuille.nom });
  }
}

/**
 * Dit à Grolot quelle feuille désigne chaque nom cité par les formules d'un envoi (`noms`) : deux postes ont pu donner
 * le même nom, et cet écran ne montre pas encore celui que Grolot a gardé.
 */
export function nommerLesFeuillesCitees(operations: Operation[], feuilles: FeuilleOmbre[]): void {
  for (const op of operations) {
    if (!Array.isArray(op.cellules)) continue;
    const formules = op.cellules
      .flatMap(({ f }: { f?: string }) => (f?.includes('!') ? [f.toLowerCase()] : []))
      .join('\n');
    const citees = feuilles.filter(({ nom }) => {
      const cite = nom.toLowerCase();
      return formules.includes(`${cite}!`) || formules.includes(`${cite.replace(/'/g, "''")}'!`);
    });
    if (citees.length) op.noms = Object.fromEntries(citees.map(({ nom, id }) => [nom, id]));
  }
}
