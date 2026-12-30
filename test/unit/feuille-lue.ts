import type { FeuilleLue } from '../../lib/grolot/editeur';

/** Feuille telle que l'éditeur la montre : ses cases par place (« ligne:colonne »), assez grande pour elles. */
export function feuilleLue(cellules: Record<string, any>, extra: Partial<FeuilleLue> = {}): FeuilleLue {
  let lignes = 0;
  let colonnes = 0;
  for (const position of Object.keys(cellules)) {
    const [r, c] = position.split(':').map(Number);
    lignes = Math.max(lignes, r + 1);
    colonnes = Math.max(colonnes, c + 1);
  }
  return {
    id: 'ws-1',
    nom: 'DPGF',
    masquee: false,
    lignes,
    colonnes,
    hauteurs: new Map(),
    largeurs: new Map(),
    lignesMasquees: new Set(),
    lignesFiltrees: new Set(),
    colonnesMasquees: new Set(),
    cellules: new Map(Object.entries(cellules)),
    niveauxLignes: new Map(),
    niveauxColonnes: new Map(),
    fusions: [],
    volets: {},
    validations: [],
    sourcesValidations: [],
    ...extra,
  };
}
