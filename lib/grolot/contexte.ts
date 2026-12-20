// Échange du clic droit avec l'hôte : le tableur décrit ce qui est sous le clic par les identifiants de Grolot
// (sheet:context { requestId, feuille, lignes, colonnes } ou { requestId, feuille, onglet: true }) et attend les
// entrées de l'hôte (host:context-items { requestId, items }) au plus DELAI_CONTEXTE ms. Sans réponse à temps, le
// menu de l'éditeur s'ouvre seul.

type Envoi = (type: string, payload?: Record<string, any>) => void;

export const DELAI_CONTEXTE = 300;

/** Entrée de l'hôte pour le menu du clic droit ; `checked` la coche, `children` ouvre un sous-menu. */
export type EntreeContexte =
  | { id: string; label: string; disabled: boolean; checked: boolean; children: EntreeContexte[] | null }
  | { separator: true };

/** Ce qui est sous le clic droit, en identifiants de Grolot ; null pour ce que Grolot ne connaît pas encore. */
export type Contexte =
  | { feuille: string | null; lignes: (string | null)[]; colonnes: (string | null)[] }
  | { feuille: string | null; onglet: true };

/** Intervalle de positions d'une sélection (lignes ou colonnes), bornes comprises. */
export type Intervalle = { debut: number; fin: number };

/**
 * Identifiants des positions couvertes par les intervalles, dans l'ordre, sans doublon. Une sélection qui dépasse
 * la fin de la feuille (colonne entière, lignes vides du bas) s'arrête à sa dernière position connue ; une
 * sélection tout entière au-delà donne sa première position, inconnue (null).
 */
export function identifiants(connus: string[], intervalles: Intervalle[]): (string | null)[] {
  const vues = new Set<number>();
  const resultat: (string | null)[] = [];
  for (const { debut, fin } of intervalles) {
    const borne = fin >= connus.length ? Math.max(debut, connus.length - 1) : fin;
    for (let p = debut; p <= borne; p++) {
      if (vues.has(p)) continue;
      vues.add(p);
      resultat.push(connus[p] ?? null);
    }
  }
  return resultat;
}

/** Intervalles des positions, dans l'ordre, les positions qui se suivent réunies ; doublons ignorés. */
export function intervalles(positions: number[]): Intervalle[] {
  const resultat: Intervalle[] = [];
  for (const p of [...new Set(positions)].sort((a, b) => a - b)) {
    const dernier = resultat[resultat.length - 1];
    if (dernier && dernier.fin + 1 === p) dernier.fin = p;
    else resultat.push({ debut: p, fin: p });
  }
  return resultat;
}

/** Entrées reçues de l'hôte, débarrassées de ce qui est mal formé ; séparateurs en tête, en fin ou doublés retirés. */
export function lireEntrees(items: unknown): EntreeContexte[] {
  const brutes = Array.isArray(items) ? items : [];
  const entrees: EntreeContexte[] = [];
  for (const item of brutes as any[]) {
    if (item?.separator === true) {
      if (entrees.length && !('separator' in entrees[entrees.length - 1])) entrees.push({ separator: true });
      continue;
    }
    if (typeof item?.id !== 'string' || typeof item?.label !== 'string') continue;
    const enfants = Array.isArray(item.children) ? lireEntrees(item.children) : null;
    if (enfants && !enfants.length) continue;
    entrees.push({
      id: item.id,
      label: item.label,
      disabled: item.disabled === true,
      checked: item.checked === true,
      children: enfants,
    });
  }
  if (entrees.length && 'separator' in entrees[entrees.length - 1]) entrees.pop();
  return entrees;
}

/** Demandes en cours à l'hôte, chacune résolue par sa réponse ou, faute de réponse, par une liste vide. */
export class DemandesContexte {
  private suivant = 0;
  private attentes = new Map<string, (entrees: EntreeContexte[]) => void>();

  constructor(
    private envoyer: Envoi,
    private delai = DELAI_CONTEXTE,
  ) {}

  demander(contexte: Contexte): Promise<EntreeContexte[]> {
    const requestId = `ctx-${++this.suivant}`;
    return new Promise((fin) => {
      const minuteur = setTimeout(() => this.terminer(requestId, []), this.delai);
      this.attentes.set(requestId, (entrees) => {
        clearTimeout(minuteur);
        fin(entrees);
      });
      this.envoyer('sheet:context', { requestId, ...contexte });
    });
  }

  /** Réponse de l'hôte : `true` si elle répond à une demande en cours. */
  repondre(payload: Record<string, any>): boolean {
    const requestId = typeof payload?.requestId === 'string' ? payload.requestId : '';
    if (!this.attentes.has(requestId)) return false;
    this.terminer(requestId, lireEntrees(payload.items));
    return true;
  }

  private terminer(requestId: string, entrees: EntreeContexte[]): void {
    const resoudre = this.attentes.get(requestId);
    if (!resoudre) return;
    this.attentes.delete(requestId);
    resoudre(entrees);
  }
}
