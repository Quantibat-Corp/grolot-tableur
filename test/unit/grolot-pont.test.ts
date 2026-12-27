import { afterEach, describe, expect, it, vi } from 'vitest';
import { AUCUNE_LIGNE, NON_LIE, PontGrolot, SAISIE_EN_COURS } from '../../lib/grolot/pont';

/** Pont lié dont la copie connaît une feuille de trois lignes et deux colonnes. */
function pont(structures: unknown[] = []) {
  const p = new PontGrolot(vi.fn()) as any;
  p.lie = true;
  p.structures = structures;
  p.vider = vi.fn();
  p.ombre.feuilles.push({ id: 'metre', wsId: 'ws1', lignes: ['l1', 'l2', 'l3'], colonnes: ['c1', 'c2'] });
  return p as PontGrolot & { vider: ReturnType<typeof vi.fn> };
}

describe('PontGrolot.localiser', () => {
  it('donne la case de l’éditeur des identifiants de Grolot', () => {
    expect(pont().localiser('metre', 'l3', 'c2')).toEqual({ wsId: 'ws1', ligne: 2, colonne: 1 });
  });

  it('null pour une case, une feuille inconnue ou un classeur non lié', () => {
    const p = pont();
    expect(p.localiser('metre', 'l9', 'c2')).toBeNull();
    expect(p.localiser('autre', 'l1', 'c1')).toBeNull();
    (p as any).lie = false;
    expect(p.localiser('metre', 'l1', 'c1')).toBeNull();
  });

  it('undefined tant que des insertions ou suppressions attendent d’être lues', () => {
    const p = pont([{ type: 'lignes+', ws: 'ws1', position: 0, nombre: 1 }]);
    expect(p.localiser('metre', 'l1', 'c1')).toBeUndefined();
    expect(p.vider).toHaveBeenCalled();
  });
});

/** Éditeur factice pour la sélection : feuille active, sélection posée sur la vue, plages relues. */
function editeurSelection() {
  const metre = { getIndex: () => 0 };
  const autre = { getIndex: () => 1 };
  let active: unknown = autre;
  const vue = { setSelection: vi.fn() };
  const win = {
    AscCommon: { gc_nMaxCol0: 16383 },
    Asc: {
      Range: class {
        constructor(
          public c1: number,
          public r1: number,
          public c2: number,
          public r2: number,
        ) {}
      },
      editor: {
        wbModel: { getWorksheetById: (id: string) => (id === 'ws1' ? metre : null), getActiveWs: () => active },
        asc_showWorksheet: vi.fn((index: number) => (active = index === 0 ? metre : autre)),
        wb: { getWorksheet: () => vue },
      },
    },
    AscCommonExcel: {
      Range: { prototype: { createFromBBox: (_ws: unknown, bbox: any) => [bbox.r1, bbox.r2, bbox.c1, bbox.c2] } },
    },
  };
  const p = pont();
  (p as any).win = () => win;
  (p as any).ombre.feuilles[0].lignes = ['l1', 'l2', 'l3', 'l4', 'l5'];
  return { p, win, vue, ouverte: () => active === metre };
}

describe('PontGrolot.selectionner', () => {
  it('ouvre la feuille, une plage de lignes entières par suite, la première en dernier pour être active', async () => {
    const { p, vue, ouverte } = editeurSelection();
    expect(await p.selectionner('metre', ['l5', 'x', 'l1', 'l2', 'l5'])).toEqual({
      lignes: ['l5', 'l1', 'l2'],
      colonne: null,
    });
    expect(ouverte()).toBe(true);
    expect(vue.setSelection).toHaveBeenCalledWith([
      [4, 4, 0, 16383],
      [0, 1, 0, 16383],
    ]);
  });

  it('colonne connue : la case de cette colonne sur chaque suite de lignes, la première en dernier', async () => {
    const { p, vue, ouverte } = editeurSelection();
    expect(await p.selectionner('metre', ['l5', 'l1', 'l2'], 'c2')).toEqual({
      lignes: ['l5', 'l1', 'l2'],
      colonne: 'c2',
    });
    expect(ouverte()).toBe(true);
    expect(vue.setSelection).toHaveBeenCalledWith([
      [4, 4, 1, 1],
      [0, 1, 1, 1],
    ]);
  });

  it('colonne inconnue ou mal formée : lignes entières', async () => {
    const { p, vue } = editeurSelection();
    for (const colonne of ['c9', 3, null]) {
      vue.setSelection.mockClear();
      expect(await p.selectionner('metre', ['l3'], colonne)).toEqual({ lignes: ['l3'], colonne: null });
      expect(vue.setSelection).toHaveBeenCalledWith([[2, 2, 0, 16383]]);
    }
  });

  it('aucune ligne connue, feuille inconnue ou classeur non lié : erreur, rien ne bouge', async () => {
    const { p, win, vue } = editeurSelection();
    await expect(p.selectionner('metre', ['x'])).rejects.toThrow(AUCUNE_LIGNE);
    await expect(p.selectionner('metre', [])).rejects.toThrow(AUCUNE_LIGNE);
    await expect(p.selectionner('autre', ['l1'])).rejects.toThrow(AUCUNE_LIGNE);
    (p as any).lie = false;
    await expect(p.selectionner('metre', ['l1'])).rejects.toThrow(AUCUNE_LIGNE);
    expect(win.Asc.editor.asc_showWorksheet).not.toHaveBeenCalled();
    expect(vue.setSelection).not.toHaveBeenCalled();
  });

  it('répond sheet:selected ou sheet:select:error à la demande de l’hôte', async () => {
    const envoyer = vi.fn();
    const { p } = editeurSelection();
    (p as any).envoyer = envoyer;
    vi.spyOn(await import('../../lib/onlyoffice/open-state'), 'waitForDocumentContentReady').mockResolvedValue(
      undefined as never,
    );
    vi.spyOn(await import('../../lib/grolot/editeur'), 'cadre').mockReturnValue({} as never);
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: ['l3'] }, 'd1');
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: 'l3' }, 'd2');
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: ['l3'], colonne: 'c1' }, 'd3');
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: ['l3'], colonne: 'c9' }, 'd4');
    expect(envoyer.mock.calls).toEqual([
      ['sheet:selected', { lignes: ['l3'], colonne: null }, 'd1'],
      ['sheet:select:error', { message: AUCUNE_LIGNE }, 'd2'],
      ['sheet:selected', { lignes: ['l3'], colonne: 'c1' }, 'd3'],
      ['sheet:selected', { lignes: ['l3'], colonne: null }, 'd4'],
    ]);
  });
});

describe('PontGrolot, saisie en cours', () => {
  afterEach(() => void vi.useRealTimers());

  function occupe() {
    vi.useFakeTimers();
    const editor: any = { isCellEdited: true, asc_closeCellEditor: vi.fn() };
    const p = pont() as any;
    p.win = () => ({ Asc: { editor } });
    return { p, editor };
  }

  it('attend la fin de la saisie puis envoie ce qui est dû', async () => {
    const { p, editor } = occupe();
    const attente = p.saisieTerminee();
    await vi.advanceTimersByTimeAsync(5_000);
    expect(p.vider).not.toHaveBeenCalled();
    editor.isCellEdited = false;
    await vi.advanceTimersByTimeAsync(100);
    await attente;
    expect(p.vider).toHaveBeenCalledOnce();
  });

  it('attend aussi la fin d’un geste ouvert, quand Grolot déplace des lignes ou des feuilles', async () => {
    const { p, editor } = occupe();
    editor.isCellEdited = false;
    let ouvert = true;
    p.gestes = { ouvert: () => ouvert };
    await p.saisieTerminee();
    expect(p.vider).toHaveBeenCalledOnce();
    const attente = p.saisieTerminee(true);
    await vi.advanceTimersByTimeAsync(5_000);
    expect(p.vider).toHaveBeenCalledOnce();
    ouvert = false;
    await vi.advanceTimersByTimeAsync(100);
    await attente;
    expect(p.vider).toHaveBeenCalledTimes(2);
  });

  it('abandonne dès qu’un autre document s’ouvre', async () => {
    const { p } = occupe();
    const refus = expect(p.saisieTerminee()).rejects.toThrow(SAISIE_EN_COURS);
    p.delier();
    await vi.advanceTimersByTimeAsync(300);
    await refus;
    expect(p.vider).not.toHaveBeenCalled();
  });

  it('refuse au bout d’une minute, sans jamais refermer la case', async () => {
    const { p, editor } = occupe();
    const refus = expect(p.saisieTerminee()).rejects.toThrow(SAISIE_EN_COURS);
    await vi.advanceTimersByTimeAsync(61_000);
    await refus;
    expect(p.vider).not.toHaveBeenCalled();
    expect(editor.asc_closeCellEditor).not.toHaveBeenCalled();
  });

  it.each([SAISIE_EN_COURS, 'editeur-occupe'])('dit à Grolot de renouveler sa demande : %s', async (motif) => {
    const p = pont() as any;
    p.envoyer = vi.fn();
    await p.repondre('sheet:applied', () => Promise.reject(new Error(motif)), 'x');
    expect(p.envoyer).toHaveBeenCalledExactlyOnceWith('sheet:busy:error', { message: SAISIE_EN_COURS }, 'x');
    await expect(p.repondre('sheet:applied', () => Promise.reject(new Error('autre')), 'x')).rejects.toThrow('autre');
  });

  it('garde dû ce qui n’a pas pu partir avant une demande de Grolot', async () => {
    vi.useFakeTimers();
    const p = pont([{ type: 'lignes+', ws: 'ws1', position: 0, nombre: 1 }]) as any;
    p.sales.add('ws1');
    await p.sansEcho(async () => p.salir('ws2'));
    expect(p.structures).toHaveLength(1);
    expect([...p.sales]).toEqual(['ws1']);
    p.vider.mockClear();
    await vi.advanceTimersByTimeAsync(500);
    expect(p.vider).toHaveBeenCalledOnce();
  });
});

describe('PontGrolot, écritures de Grolot', () => {
  it('refuse une demande quand le classeur n’est pas lié, au lieu de la dire faite', async () => {
    const p = pont() as any;
    p.win = () => ({});
    p.delier();
    p.saisieTerminee = vi.fn();
    await expect(p.appliquer([])).rejects.toThrow(NON_LIE);
    expect(p.saisieTerminee).not.toHaveBeenCalled();
  });

  it('une écriture d’un document fermé ne retient ni ne fait taire celles du suivant', async () => {
    const p = pont() as any;
    p.win = () => ({});
    p.saisieTerminee = vi.fn(() => new Promise(() => {}));
    void p.appliquer([]);
    await vi.waitFor(() => expect(p.saisieTerminee).toHaveBeenCalled());
    void p.ecritures.enSilence(() => new Promise(() => {}));
    const { ecritures } = p;
    p.delier();
    expect(p.ecritures).not.toBe(ecritures);
    await expect(p.appliquer([])).rejects.toThrow(NON_LIE);
    p.lie = true;
    p.salir('ws1');
    expect([...p.sales]).toEqual(['ws1']);
    clearTimeout(p.minuteur);
  });

  it.each(['lier', 'appliquer'])(
    '%s : charge les polices avant d’écrire, jamais dans un document fermé',
    async (geste) => {
      const cellules = [{ l: 'l1', c: 'c1', s: { fn: 'Georgia' } }];
      const [instantane, operations] = [{ feuilles: [{ cellules }] }, [{ op: 'cellules.ecrire', cellules }]];
      const charges: (() => void)[] = [];
      const LoadFonts = vi.fn((_noms: string[], fin: () => void) => void charges.push(fin));
      const p = pont() as any;
      p.win = () => ({ AscCommon: { g_font_loader: { LoadFonts } } });
      const ecrire = (p.alignerEcran = p.sansEcho = vi.fn(async () => {}));
      p.saisieTerminee = vi.fn(async () => {});
      const demander = () => (geste === 'lier' ? p.lier(instantane) : p.appliquer(operations));
      const faite = demander();
      await vi.waitFor(() => expect(LoadFonts).toHaveBeenCalledOnce());
      expect(ecrire).not.toHaveBeenCalled();
      charges[0]();
      await faite;
      expect(ecrire).toHaveBeenCalledOnce();
      const refus = expect(demander()).rejects.toThrow(NON_LIE);
      await vi.waitFor(() => expect(LoadFonts).toHaveBeenCalledTimes(2));
      p.delier();
      charges[1]();
      await refus;
      expect(ecrire).toHaveBeenCalledOnce();
    },
  );

  it('ne renvoie rien tant qu’une autre demande écrit encore', async () => {
    const p = pont() as any;
    let finir = () => {};
    const longue = p.sansEcho(() => new Promise<void>((fin) => (finir = fin)));
    await p.sansEcho(async () => {});
    p.salir('ws1');
    expect(p.sales.size).toBe(0);
    finir();
    await longue;
    p.salir('ws1');
    expect([...p.sales]).toEqual(['ws1']);
    clearTimeout(p.minuteur);
  });
});
