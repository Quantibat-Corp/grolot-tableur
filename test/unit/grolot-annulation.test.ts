import { describe, expect, it, vi } from 'vitest';
import { Annulation, effetDunDeplacement } from '../../lib/grolot/annulation';
import type { Operation } from '../../lib/grolot/ombre';

describe('ce que Ctrl+Z défait après une écriture de Grolot', () => {
  /** Pile du moteur : un geste neuf efface ceux à refaire. */
  const pile = (Points: string[], Index: number) => ({
    Points,
    Index,
    ForceSave: false,
    _sendCanUndoRedo: vi.fn(),
    Clear() {
      this.Points.length = 0;
      this.Index = -1;
      this.ForceSave = false;
    },
    ecrire(point: string) {
      this.Points[(this.Index += 1)] = point;
      this.Points.length = this.Index + 1;
    },
  });

  it('les gestes d’avant, et ceux à refaire, sans l’écriture', () => {
    const historique = pile(['un', 'deux', 'refaire'], 1);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer('sortir');
    expect([historique.Points, historique.Index]).toEqual([['un', 'deux', 'refaire'], 1]);
    expect(historique._sendCanUndoRedo).toHaveBeenCalledOnce();
    expect(historique.ForceSave).toBe(true);
  });

  it('l’écriture comme les gestes d’avant quand elle reste', () => {
    const historique = pile(['un', 'refaire'], 0);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer('rester');
    expect([historique.Points, historique.Index, historique.ForceSave]).toEqual([['un', 'Grolot'], 1, true]);
  });

  it('plus rien quand elle efface', () => {
    const historique = pile(['un', 'deux'], 1);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer('effacer');
    expect([historique.Points, historique.Index, historique.ForceSave]).toEqual([[], -1, true]);
  });
});

describe('effet d’un déplacement sur la pile', () => {
  const ombre = {
    parId: (id: string) =>
      id === 'f'
        ? {
            cellules: new Map([
              ['pleine|a', { t: 's', v: 'Texte' }],
              ['notee|a', { t: 's', v: '', n: 'Note' }],
              ['calculee|a', { t: 'n', v: '', f: '=A1' }],
              ['vide|a', { t: 's', v: '', s: { b: true } }],
              ['pleine|vierge', { t: 's', v: '', s: { b: true } }],
            ]),
          }
        : undefined,
  } as never;
  const lignes = (...ids: string[]) => ({ op: 'lignes.supprimer', feuille: 'f', ids });
  const ajoutee = { op: 'lignes.inserer', feuille: 'f', position: 0, ids: ['neuve'] };

  it.each<[string, Operation[], string]>([
    ['ligne vide retirée', [lignes('vide', 'inconnue')], 'rester'],
    ['colonne vide retirée', [{ op: 'colonnes.supprimer', feuille: 'f', ids: ['vierge'] }], 'rester'],
    ['ligne ajoutée d’ici par la page', [{ ...ajoutee, decaler: true }], 'rester'],
    ['ligne ajoutée ailleurs', [ajoutee], 'effacer'],
    ['ligne remplie retirée', [lignes('vide', 'pleine')], 'effacer'],
    ['ligne qui porte une note', [lignes('notee')], 'effacer'],
    ['ligne qui porte une formule', [lignes('calculee')], 'effacer'],
    ['colonne remplie retirée', [{ op: 'colonnes.supprimer', feuille: 'f', ids: ['a'] }], 'effacer'],
    ['autre changement dans la même demande', [lignes('vide'), { op: 'cellules.ecrire', feuille: 'f' }], 'effacer'],
    ['feuille rangée', [{ op: 'feuille.modifier', feuille: 'f', position: 1 }], 'effacer'],
  ])('%s', (_titre, operations, effet) => {
    expect(effetDunDeplacement(operations, ombre)).toBe(effet);
  });
});
