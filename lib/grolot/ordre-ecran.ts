// Ordre des lignes et des colonnes à l'écran pendant une écriture de Grolot. Il suit ce que l'éditeur insère et retire
// vraiment, pas ce qui lui est demandé : une insertion refusée ou annulée ne décale jamais les identifiants, et une
// saisie qui suit part toujours sur sa ligne.

import { nouvelId, type Ombre, type Structure } from './ombre';

type Etendue = { ws: string; axe: 'lignes' | 'colonnes'; ajout: boolean; debut: number; nombre: number };

const etendue = (m: Structure): Etendue => {
  const axe = m.type === 'lignes+' || m.type === 'lignes-' ? 'lignes' : 'colonnes';
  if ('nombre' in m) return { ws: m.ws, axe, ajout: true, debut: m.position, nombre: m.nombre };
  return { ws: m.ws, axe, ajout: false, debut: m.debut, nombre: m.fin - m.debut + 1 };
};

export class OrdreEcran {
  /** Mouvements faits et identifiants déplacés, du premier au dernier. */
  private faits: { mouvement: Etendue; ids: string[] }[] = [];

  /** `signales` : mouvements que l'éditeur annonce pendant l'écriture, au fur et à mesure. */
  constructor(
    private ombre: Ombre,
    private signales: Structure[],
  ) {}

  /** Reporte le mouvement demandé, `ids` ajoutés pour une insertion ; faux si l'éditeur n'a rien déplacé. */
  suivre(ids: string[] = []): boolean {
    const mouvements = this.signales.splice(0).map(etendue);
    for (const mouvement of mouvements) this.faits.push({ mouvement, ids: this.deplacer(mouvement, ids) });
    return mouvements.length > 0;
  }

  /** Reporte ce que l'éditeur a défait en refermant son action, dernier mouvement d'abord ; vrai s'il a défait. */
  defaire(): boolean {
    const mouvements = this.signales.splice(0).map(etendue);
    for (const mouvement of mouvements) {
      const { ws, axe, ajout, debut, nombre } = mouvement;
      const fait = this.faits.at(-1);
      const inverse =
        fait &&
        fait.mouvement.ws === ws &&
        fait.mouvement.axe === axe &&
        fait.mouvement.ajout !== ajout &&
        fait.mouvement.debut === debut &&
        fait.mouvement.nombre === nombre;
      this.deplacer(mouvement, inverse ? fait.ids : []);
      if (inverse) this.faits.pop();
    }
    return mouvements.length > 0;
  }

  private deplacer({ ws, axe, ajout, debut, nombre }: Etendue, ids: string[]): string[] {
    const liste = this.ombre.parWs(ws)?.[axe];
    if (!liste) return [];
    if (!ajout) return liste.splice(debut, nombre);
    const inserees = ids.length === nombre ? ids : Array.from({ length: nombre }, nouvelId);
    liste.splice(debut, 0, ...inserees);
    return inserees;
  }
}
