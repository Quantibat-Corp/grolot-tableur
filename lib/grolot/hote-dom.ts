// Dessin commun des éléments que Grolot pose dans la barre de l'éditeur : icônes au trait et teinte de la barre.

const NS = 'http://www.w3.org/2000/svg';

/** Icône au trait (24 × 24) faite de ces chemins, à la couleur du texte. */
export function icone(doc: Document, chemins: string[], taille = 16, epaisseur = '1.8'): SVGSVGElement {
  const svg = doc.createElementNS(NS, 'svg');
  for (const [nom, valeur] of Object.entries({
    width: String(taille),
    height: String(taille),
    viewBox: '0 0 24 24',
    fill: 'none',
    stroke: 'currentColor',
    'stroke-width': epaisseur,
    'stroke-linecap': 'round',
    'stroke-linejoin': 'round',
    'aria-hidden': 'true',
  }))
    svg.setAttribute(nom, valeur);
  for (const d of chemins) {
    const path = doc.createElementNS(NS, 'path');
    path.setAttribute('d', d);
    svg.appendChild(path);
  }
  return svg;
}

/** Couleur de fond de la barre du titre, remontée jusqu'au premier fond opaque. */
export function teinteBarre(element: HTMLElement): string {
  for (let noeud: HTMLElement | null = element; noeud; noeud = noeud.parentElement) {
    const fond = noeud.ownerDocument.defaultView?.getComputedStyle(noeud).backgroundColor;
    if (fond && fond !== 'transparent' && !/rgba\(.*,\s*0\)$/.test(fond)) return fond;
  }
  return '#446995';
}

export const CHEVRON = ['m6 9 6 6 6-6'];
export const COCHE = ['m5 12 5 5 9-10'];
