import { describe, expect, it } from 'vitest';
import { perte } from '../../lib/grolot/controle-ecriture';

type Case = { t: 'n' | 's'; v: string; f?: string };
const s = (v: string): Case => ({ t: 's', v });
const n = (v: string, f?: string): Case => ({ t: 'n', v, ...(f ? { f } : {}) });
const cases = (contenu: Record<string, Case>) => new Map(Object.entries(contenu));
const AVANT = cases({ 'l1|c1': s('Murs'), 'l2|c1': s('Sols'), 'l2|c2': n('3', '=1+2') });
const toutes = () => true;

describe('contrôle d’une écriture de Grolot', () => {
  it('accepte une écriture faite', () => {
    const apres = cases({ 'l1|c1': s('Murs'), 'l2|c1': s('Plafonds'), 'l2|c2': n('4', '=1+2') });
    expect(perte(AVANT, apres, cases({ 'l2|c1': s('Plafonds') }), true, toutes)).toBeNull();
  });

  it('voit des valeurs qui ne sont pas arrivées', () => {
    expect(perte(AVANT, AVANT, cases({ 'l2|c1': s('Plafonds') }), false, toutes)).toBe('valeurs');
    expect(perte(AVANT, AVANT, cases({ 'n1|c1': s('Neuve') }), false, toutes)).toBe('valeurs');
  });

  it('voit des lignes qui n’ont pas bougé : le contenu d’une ligne se lit sous l’identifiant d’une autre', () => {
    const apres = cases({ 'n1|c1': s('Murs'), 'l1|c1': s('Sols') });
    expect(perte(AVANT, apres, cases({}), true, toutes)).toBe('ordre');
  });

  it('ne prend pas pour une perte ce que l’éditeur réécrit à sa façon', () => {
    const avant = cases({ 'l1|c1': n('12.5'), 'l2|c1': s('Total') });
    // Déjà écrit, sous une autre forme.
    expect(perte(avant, avant, cases({ 'l1|c1': n('12.50') }), false, toutes)).toBeNull();
    // Une date devient un nombre : l'autre case écrite prouve que l'éditeur a accepté.
    const date = cases({ 'l1|c1': n('12.5'), 'l2|c1': s('Somme') });
    expect(perte(avant, date, cases({ 'l1|c1': s('12/05'), 'l2|c1': s('Somme') }), false, toutes)).toBeNull();
  });

  it('laisse de côté les formules recalculées et les cases supprimées', () => {
    const apres = cases({ 'l2|c1': s('Sols'), 'l2|c2': n('9', '=1+2') });
    expect(perte(AVANT, apres, cases({ 'l1|c1': s('Perdue') }), true, (cle) => !cle.startsWith('l1|'))).toBeNull();
  });
});
