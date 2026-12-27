import { describe, expect, it, vi } from 'vitest';
import { installerNomsCites } from '../../lib/grolot/noms-cites';

describe('noms de feuilles cités sans guillemets', () => {
  const installe = (seSuffit = vi.fn(() => true)) => {
    const win = { AscCommon: { rx_test_ws_name: { test: seSuffit } } };
    expect(installerNomsCites(win)).toBe(true);
    return { win, seSuffit, regle: win.AscCommon.rx_test_ws_name as { test(nom: string): boolean } };
  };

  it.each(['Métré', 'Feuil1', 'Lot_1', 'Lot.1', 'ÉTÉ', '屋根', 'Récap2', 'Croquis', 'RC_1'])('%s', (nom) => {
    expect(installe().regle.test(nom)).toBe(true);
  });

  it.each(["L'été", 'Lot 1', 'Lot🏠', 'N°1', 'm²', '1er', 'R1C1', 'rc', 'R', 'c2', 'True', 'Lot–1', '.x', ''])(
    '« %s » entre guillemets',
    (nom) => {
      expect(installe().regle.test(nom)).toBe(false);
    },
  );

  it('garde les refus du moteur, et ne se pose qu’une fois', () => {
    const { win, seSuffit, regle } = installe(vi.fn(() => false));
    const posee = regle.test;
    installerNomsCites(win);
    expect(regle.test).toBe(posee);
    expect(regle.test('LOG10')).toBe(false);
    expect(seSuffit).toHaveBeenCalledOnce();
  });

  it('sans moteur chargé, rien', () => {
    expect(installerNomsCites(undefined)).toBe(false);
  });
});
