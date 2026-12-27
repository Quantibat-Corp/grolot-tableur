import { describe, expect, it } from 'vitest';
import { installerControleBoucle } from '../../lib/grolot/controle-boucle';

const moteur = (controler: (...args: unknown[]) => boolean) => {
  class Formule {}
  (Formule.prototype as any).isRecursiveCondFormula = controler;
  return { win: { AscCommonExcel: { parserFormula: Formule } }, formule: new Formule() as any };
};

describe('installerControleBoucle', () => {
  it('garde la réponse du moteur', () => {
    const recus: unknown[][] = [];
    const { win, formule } = moteur((...args) => recus.push(args) > 0);
    expect([installerControleBoucle(win), installerControleBoucle(win)]).toEqual([true, true]);
    expect(formule.isRecursiveCondFormula('IF', [1])).toBe(true);
    expect(recus).toEqual([['IF', [1]]]);
  });

  it('ne trouve pas de boucle quand le contrôle s’arrête', () => {
    const { win, formule } = moteur(() => {
      throw new TypeError('type');
    });
    installerControleBoucle(win);
    expect(formule.isRecursiveCondFormula('ROUND')).toBe(false);
  });

  it('ne fait rien sur un moteur inconnu', () => {
    expect([installerControleBoucle(null), installerControleBoucle({ AscCommonExcel: {} })]).toEqual([false, false]);
  });
});
