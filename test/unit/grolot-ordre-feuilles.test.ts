import { describe, expect, it, vi } from 'vitest';
import { feuilleVide } from '../../lib/grolot/ombre';
import { placeDe, ranger, rangements } from '../../lib/grolot/ordre-feuilles';

const copie = (noms: string) => [...noms].map((nom) => feuilleVide(`id-${nom}`, nom, nom));
const ordre = (feuilles: { nom: string }[]) => feuilles.map(({ nom }) => nom).join('');

describe('ordre des feuilles', () => {
  it('une feuille déplacée donne une opération, même envoyée au bout', () => {
    for (const [avant, apres, attendues] of [
      ['ABCD', 'BCDA', [['A', 3, 'D']]],
      ['ABCD', 'DABC', [['D', 0, '']]],
      ['ABCD', 'ACBD', [['B', 2, 'C']]],
      ['ABCD', 'ACDB', [['B', 3, 'D']]],
      ['ABCD', 'ABCD', []],
    ] as const) {
      const feuilles = copie(avant);
      const ops = rangements(feuilles, [...apres]);
      expect(ops).toEqual(
        attendues.map(([nom, position, voisine]) => ({
          op: 'feuille.modifier',
          feuille: `id-${nom}`,
          position,
          apres_feuille: voisine && `id-${voisine}`,
        })),
      );
      expect(ordre(feuilles)).toBe(apres);
    }
  });

  it('retrouve n’importe quel ordre, une opération par feuille au plus', () => {
    const tous = (reste: string): string[] =>
      reste ? [...reste].flatMap((nom) => tous(reste.replace(nom, '')).map((suite) => nom + suite)) : [''];
    for (const apres of tous('ABCDE')) {
      const feuilles = copie('ABCDE');
      const ops = rangements(feuilles, [...apres]);
      expect(ordre(feuilles)).toBe(apres);
      expect(ops.length).toBeLessThan(5);
      // Rejouées une à une sur l'ordre de départ, par le rang comme par la voisine, elles donnent le même.
      for (const lire of [
        (op: any) => op.position,
        (op: any, reste: string[]) => (op.apres_feuille ? reste.indexOf(op.apres_feuille.slice(3)) + 1 : 0),
      ]) {
        const joue = [...'ABCDE'];
        for (const op of ops) {
          joue.splice(joue.indexOf(op.feuille.slice(3)), 1);
          joue.splice(lire(op, joue), 0, op.feuille.slice(3));
        }
        expect(joue.join('')).toBe(apres);
      }
    }
  });

  it('place une feuille neuve contre celle qui la précède à l’écran', () => {
    expect(placeDe(copie('ABC'), ['A', 'N', 'B', 'C'], 'N')).toEqual({ position: 1, apres_feuille: 'id-A' });
    expect(placeDe(copie('ABC'), ['N', 'A', 'B', 'C'], 'N')).toEqual({ position: 0, apres_feuille: '' });
    // B vient aussi de changer de place : elle reste sa voisine.
    expect(placeDe(copie('ABC'), ['B', 'N', 'A', 'C'], 'N')).toEqual({ position: 2, apres_feuille: 'id-B' });
  });

  it('range à l’écran au rang de Grolot, sans toucher à une feuille déjà en place ou que l’éditeur garde', () => {
    for (const [nom, position, attendu, bougee, fige] of [
      ['A', 2, 'BCAD', true, false],
      ['D', 1, 'ADBC', true, false],
      ['B', 1, 'ABCD', false, false],
      ['A', 40, 'BCDA', true, false],
      ['A', 2, 'ABCD', false, true],
    ] as const) {
      const ecran = [...'ABCD'];
      const deplacer = (de: number, a: number) => void (fige || ecran.splice(a, 0, ...ecran.splice(de, 1)));
      const [updateWorksheetByModel, sheetsChanged] = [vi.fn(), vi.fn()];
      const wbModel = { replaceWorksheet: deplacer, getWorksheet: (rang: number) => ({ getId: () => ecran[rang] }) };
      const win = { Asc: { editor: { wbModel, wb: { updateWorksheetByModel }, sheetsChanged } } };
      const feuilles = copie('ABCD');
      expect(ranger(win, { feuilles }, feuilles['ABCD'.indexOf(nom)], position)).toBe(bougee);
      // Les vues et la barre des onglets suivent le modèle.
      expect(updateWorksheetByModel).toHaveBeenCalledTimes(sheetsChanged.mock.calls.length);
      expect(sheetsChanged).toHaveBeenCalledTimes(bougee || fige ? 1 : 0);
      expect([ecran.join(''), ordre(feuilles)]).toEqual([attendu, attendu]);
    }
  });
});
