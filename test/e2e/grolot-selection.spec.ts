import type { Frame } from '@playwright/test';
import { capturer, envoyer, lier, ouvrir, recus, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/**
 * Sélection de lignes demandée par l'hôte (sheet:select) dans l'éditeur réel : feuille ouverte, lignes entières
 * sélectionnées (une plage par suite de lignes), ou leur case d'une colonne connue, la première active et à l'écran,
 * rien d'écrit ; identifiants inconnus ignorés, aucune ligne connue : rien ne bouge.
 */
const selection = (frame: Frame) =>
  frame.evaluate(() => {
    const w = window as any;
    const ws = w.Asc.editor.wbModel.getActiveWs();
    const vue = w.Asc.editor.wb.getWorksheet();
    const s = ws.selectionRange;
    return {
      feuille: ws.getName(),
      plages: s.ranges.map((r: any) => [r.r1, r.r2, r.c1, r.c2 === w.AscCommon.gc_nMaxCol0 ? 'max' : r.c2]),
      active: [s.activeCell.row, s.activeCell.col],
      haut: vue.visibleRange.r1,
    };
  });

for (const langue of ['fr-FR', 'en-US']) {
  test.describe(`Grolot : sélection de lignes (${langue})`, () => {
    test.use({ locale: langue });
    test.describe.configure({ timeout: 240_000 });

    test(`CLS-SEL : feuille ouverte, lignes entières sélectionnées, rien d'écrit (${langue})`, async ({ page }) => {
      const frame = await ouvrir(page);
      const nom = await lier(page, frame);
      // L'utilisateur descend dans la feuille, puis ouvre une autre feuille du classeur.
      await frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().scrollVertical(40));
      expect((await selection(frame)).haut).toBeGreaterThan(30);
      await envoyer(page, 'sheet:apply', {
        operations: [{ op: 'feuille.creer', id: 'autre', nom: 'Autre', position: 1, role: 'libre' }],
      });
      await frame.evaluate(() => {
        const api = (window as any).Asc.editor;
        api.asc_showWorksheet(api.wbModel.getWorksheetByName('Autre').getIndex());
      });
      expect((await selection(frame)).feuille).toBe('Autre');
      await viderRecus(page);

      const reponse = await envoyer(page, 'sheet:select', { feuille: 'metre', lignes: ['l4', 'inconnue', 'l1', 'l2'] });
      expect(reponse).toMatchObject({ type: 'sheet:selected', payload: { lignes: ['l4', 'l1', 'l2'] } });
      expect(await selection(frame)).toEqual({
        feuille: nom,
        plages: [
          [3, 3, 0, 'max'],
          [0, 1, 0, 'max'],
        ],
        active: [0, 0],
        haut: 0,
      });
      await capturer(page, `12-selection-lignes-${langue}`);

      // Colonne connue : la case de cette colonne sur chaque suite de lignes, la première active ; inconnue : lignes
      // entières.
      const cases = await envoyer(page, 'sheet:select', {
        feuille: 'metre',
        lignes: ['l4', 'l1', 'l2'],
        colonne: 'c3',
      });
      expect(cases).toMatchObject({ type: 'sheet:selected', payload: { lignes: ['l4', 'l1', 'l2'], colonne: 'c3' } });
      expect(await selection(frame)).toEqual({
        feuille: nom,
        plages: [
          [3, 3, 2, 2],
          [0, 1, 2, 2],
        ],
        active: [0, 2],
        haut: 0,
      });
      await capturer(page, `13-selection-cases-${langue}`);
      const sansColonne = await envoyer(page, 'sheet:select', { feuille: 'metre', lignes: ['l2'], colonne: 'c9' });
      expect(sansColonne).toMatchObject({ type: 'sheet:selected', payload: { lignes: ['l2'], colonne: null } });
      expect((await selection(frame)).plages).toEqual([[1, 1, 0, 'max']]);

      // Aucune ligne connue, ou feuille inconnue : erreur, rien ne bouge.
      const avant = await selection(frame);
      for (const demande of [
        { feuille: 'metre', lignes: ['inconnue'] },
        { feuille: 'metre', lignes: [] },
        { feuille: 'inconnue', lignes: ['l1'] },
      ]) {
        const refus = await envoyer(page, 'sheet:select', demande);
        expect(refus).toMatchObject({ type: 'sheet:select:error', payload: { message: 'Aucune ligne trouvée.' } });
      }
      expect(await selection(frame)).toEqual(avant);

      // Aucune écriture, aucun écho d'ouverture de feuille.
      await envoyer(page, 'sheet:flush');
      expect(await recus(page, 'sheet:changes')).toEqual([]);
      expect(await recus(page, 'sheet:shown')).toEqual([]);
    });
  });
}
