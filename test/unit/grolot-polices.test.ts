import { afterEach, describe, expect, it, vi } from 'vitest';
import { chargerPolices } from '../../lib/grolot/polices';

describe('chargerPolices', () => {
  afterEach(() => vi.useRealTimers());

  const editeur = (LoadFonts = vi.fn((_noms: string[], fin: () => void) => fin())) => ({
    LoadFonts,
    win: { AscCommon: { g_font_loader: { LoadFonts } } },
  });

  it('demande une fois chaque police des cases écrites', async () => {
    const { LoadFonts, win } = editeur();
    await chargerPolices(win, [{ s: { fn: 'Georgia' } }, { s: { fn: 'Georgia' } }, { s: { fn: 'Impact' } }, {}]);
    expect(LoadFonts.mock.calls.map(([noms]) => noms)).toEqual([['Georgia', 'Impact']]);
  });

  it('ne demande rien sans police', async () => {
    const { LoadFonts, win } = editeur();
    await chargerPolices(win, [{}, { s: null }, { s: {} }]);
    expect(LoadFonts).not.toHaveBeenCalled();
  });

  it('n’attend pas une police qui ne vient jamais', async () => {
    vi.useFakeTimers();
    const attente = chargerPolices(editeur(vi.fn()).win, [{ s: { fn: 'Absente' } }]);
    await vi.advanceTimersByTimeAsync(5_000);
    await expect(attente).resolves.toBeUndefined();
  });
});
