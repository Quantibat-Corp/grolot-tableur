import type { Frame, Page } from '@playwright/test';
import { NOM_ODS, NOMS_MINUTES, NOMS_XLSX, odsImport, xlsxImport, xlsxMinutes } from './lib/classeurs-import';
import { capturer, envoyer, lier, ouvrir, recus, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { toBase64 } from './lib/ooxml';

/**
 * Import de feuilles (sheet:import) dans l'éditeur réel : les feuilles d'un fichier du poste ajoutées après celles du
 * classeur, lues par le convertisseur de l'éditeur, envoyées à l'hôte comme un ajout de l'utilisateur, la première
 * ouverte ; nom déjà pris suffixé, fichier illisible et lecture seule refusés sans rien ajouter.
 */
const XLSX = toBase64(xlsxImport());
const ODS = toBase64(odsImport());

/** Demande d'import avec sa réponse ; les octets passent en Uint8Array, comme depuis l'hôte. */
const importer = (page: Page, b64: string, fileName: string) =>
  page.evaluate(
    ([b, nom]) => {
      const bin = atob(b);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      return (window as any).__envoyer('sheet:import', { bytes, fileName: nom });
    },
    [b64, fileName] as const,
  );

/**
 * Ce que l'éditeur montre d'une feuille : valeurs, formules, fusions, largeur de A (en caractères), hauteur de la
 * ligne 1 (en points), gras de A1.
 */
const feuille = (frame: Frame, nom: string) =>
  frame.evaluate((n) => {
    const ws = (window as any).Asc.editor.wbModel.getWorksheetByName(n);
    if (!ws) return null;
    const cases: Record<string, string> = {};
    ws.getRange3(0, 0, ws.getRowsCount() - 1, ws.getColsCount() - 1)._foreachNoEmpty((c: any) => {
      const f = c.getFormula();
      cases[`${c.nRow}:${c.nCol}`] = f ? `=${f} -> ${c.getValueWithoutFormat()}` : c.getValueWithoutFormat();
    });
    const fusions: string[] = [];
    ws.mergeManager?.getAll?.().forEach((m: any) => fusions.push(m.bbox.getName()));
    return {
      cases,
      fusions,
      largeurA: Math.round(ws.getColWidth(0)),
      hauteur1: Math.round(ws.getRowHeight(0)),
      grasA1: Boolean(ws.getRange2('A1').getFont().getBold()),
    };
  }, nom);

const noms = (frame: Frame) =>
  frame.evaluate(() => (window as any).Asc.editor.wbModel.aWorksheets.map((ws: any) => ws.getName()));
const active = (frame: Frame) => frame.evaluate(() => (window as any).Asc.editor.wbModel.getActiveWs().getName());

for (const langue of ['fr-FR', 'en-US']) {
  test.describe(`Grolot : import de feuilles (${langue})`, () => {
    test.use({ locale: langue });
    test.describe.configure({ timeout: 240_000 });

    test(`CLS-IMP : xlsx puis ods ajoutés, nom déjà pris, envoi comme un ajout, première feuille ouverte (${langue})`, async ({
      page,
    }) => {
      const frame = await ouvrir(page);
      const existante = await lier(page, frame);
      await viderRecus(page);

      const reponse = await importer(page, XLSX, 'Métré entreprise.xlsx');
      expect(reponse.type).toBe('sheet:imported');
      expect(await noms(frame)).toEqual([existante, ...NOMS_XLSX]);
      expect(await active(frame)).toBe(NOMS_XLSX[0]);

      expect(await feuille(frame, NOMS_XLSX[0])).toEqual({
        cases: {
          '0:0': 'Métré des peintures',
          '1:0': 'Désignation',
          '1:1': 'Quantité',
          '1:2': 'PU',
          '1:3': 'Total',
          '1:4': '=Récap!A2 -> 5',
          '2:0': 'Murs',
          '2:1': '12.5',
          '2:2': '8',
          '2:3': '=B3*C3 -> 100',
          '3:0': 'Plafonds',
          '3:1': '20',
          '3:2': '10',
          '3:3': '=B4*C4 -> 200',
          '4:0': 'Total',
          '4:3': '=SUM(D3:D4) -> 300',
        },
        fusions: ['A1:D1'],
        largeurA: 30,
        hauteur1: 30,
        grasA1: true,
      });
      expect((await feuille(frame, NOMS_XLSX[1]))!.cases).toEqual({
        '0:0': 'Total du métré',
        '0:1': '=Métré!D5 -> 300',
        '1:0': '5',
        '1:1': `="Métré!D5"&Métré!A3 -> Métré!D5Murs`,
      });

      // Envoyé comme un ajout de l'utilisateur : création de chaque feuille, puis lignes, colonnes et cellules.
      const ops = (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
      const creees = ops.filter((op: any) => op.op === 'feuille.creer');
      expect(creees.map((op: any) => [op.nom, op.position])).toEqual([
        [NOMS_XLSX[0], 1],
        [NOMS_XLSX[1], 2],
      ]);
      expect(creees.every((op: any) => !('role' in op))).toBe(true);
      expect(reponse.payload).toEqual({ feuilles: creees.map((op: any) => op.id) });
      const metre = creees[0].id;
      const ecrites = ops
        .filter((op: any) => op.op === 'cellules.ecrire' && op.feuille === metre)
        .flatMap((op: any) => op.cellules);
      expect(ecrites.filter((c: any) => c.f).map((c: any) => c.f)).toEqual([
        '=Récap!A2',
        '=B3*C3',
        '=B4*C4',
        '=SUM(D3:D4)',
      ]);
      expect(ops.some((op: any) => op.feuille === metre && op.op.startsWith('lignes.'))).toBe(true);
      expect(await recus(page, 'sheet:shown')).toEqual([{ type: 'sheet:shown', payload: { feuille: metre } }]);
      await capturer(page, `10-import-xlsx-${langue}`);

      // Même fichier une seconde fois : noms suffixés, la formule suit la feuille renommée.
      await viderRecus(page);
      const encore = await importer(page, XLSX, 'Métré entreprise.xlsx');
      expect(encore.type).toBe('sheet:imported');
      expect(await noms(frame)).toEqual([existante, ...NOMS_XLSX, 'Métré (2)', 'Récap (2)']);
      expect((await feuille(frame, 'Récap (2)'))!.cases).toMatchObject({
        '0:1': "='Métré (2)'!D5 -> 300",
        '1:1': `="Métré!D5"&'Métré (2)'!A3 -> Métré!D5Murs`,
      });
      expect((await feuille(frame, 'Métré (2)'))!.cases['1:4']).toBe("='Récap (2)'!A2 -> 5");
      expect((await feuille(frame, NOMS_XLSX[1]))!.cases['0:1']).toBe('=Métré!D5 -> 300');
      expect(await active(frame)).toBe('Métré (2)');

      // Ods : une feuille, fusion, largeur et formule lues.
      await viderRecus(page);
      const ods = await importer(page, ODS, 'Relevé.ods');
      expect(ods.type).toBe('sheet:imported');
      expect(ods.payload.feuilles).toHaveLength(1);
      expect(await active(frame)).toBe(NOM_ODS);
      const lue = await feuille(frame, NOM_ODS);
      expect(lue!.cases).toEqual({ '0:0': 'Relevé des sols', '1:0': '3', '1:1': '4', '1:2': '=A2*B2 -> 12' });
      expect(lue!.fusions).toEqual(['A1:B1']);
      expect(lue!.largeurA).toBeGreaterThan(20);
      await capturer(page, `11-import-ods-${langue}`);

      // Annuler retire les feuilles collées d'un coup, comme un collage.
      await viderRecus(page);
      await frame.evaluate(() => (window as any).Asc.editor.asc_Undo());
      await envoyer(page, 'sheet:flush');
      expect(await noms(frame)).toEqual([existante, ...NOMS_XLSX, 'Métré (2)', 'Récap (2)']);
      expect((await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations)).toEqual([
        { op: 'feuille.supprimer', feuille: ods.payload.feuilles[0] },
      ]);
    });

    test(`CLS-IMP-3 : minutes filtrées, zone d'impression, plages nommées et tableau Excel (${langue})`, async ({
      page,
    }) => {
      const frame = await ouvrir(page);
      const existante = await lier(page, frame);
      await viderRecus(page);

      const reponse = await importer(page, toBase64(xlsxMinutes()), 'Minutes.xlsx');
      expect(reponse.type).toBe('sheet:imported');
      expect(await noms(frame)).toEqual([existante, ...NOMS_MINUTES]);
      const ops = (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
      const envoyees = (feuille: string) =>
        ops
          .filter((op: any) => op.op === 'cellules.ecrire' && op.feuille === feuille)
          .flatMap((op: any) => op.cellules)
          .map((c: any) => (c.f ? `${c.f} -> ${c.v}` : c.v));
      const [releve, ouvrages] = reponse.payload.feuilles;
      // Grolot ne garde ni nom défini ni tableau : chaque formule part avec les cases qu'elle lit.
      expect(envoyees(releve)).toEqual(
        expect.arrayContaining([
          '=SUM(Relevé!$C$2:$C$5) -> 100',
          '=E1*(1+0.2) -> 120',
          '100',
          '7',
          '=SUM(Relevé!$C$2:$C$5*2) -> 200',
        ]),
      );
      expect(envoyees(ouvrages)).toEqual(
        expect.arrayContaining([
          '=Ouvrages!$B2*Ouvrages!$C2 -> 120',
          '=Ouvrages!$B3*Ouvrages!$C3 -> 80',
          '=SUM(Ouvrages!$D$2:$D$3) -> 200',
        ]),
      );
      // Le tableau disparaît aussi de cet écran : complété ici, il y agrandirait des sommes que les autres ne voient pas.
      const restes = await frame.evaluate(() =>
        (window as any).Asc.editor.wbModel.aWorksheets.flatMap((ws: any) => ws.TableParts ?? []),
      );
      expect(restes).toHaveLength(0);
      // Le filtre reste sur cet écran : les lignes qu'il cache ne partent pas masquées.
      expect(ops.filter((op: any) => op.masquee || op.lignes?.some?.((l: any) => l.m))).toEqual([]);
    });

    test(`CLS-IMP-2 : fichier illisible, format refusé, lecture seule (${langue})`, async ({ page }) => {
      const frame = await ouvrir(page);
      const existante = await lier(page, frame);
      await viderRecus(page);

      const illisible = await importer(page, toBase64(new TextEncoder().encode('pas un classeur')), 'Métré.xlsx');
      expect(illisible).toMatchObject({ type: 'sheet:import:error', payload: { message: 'Fichier illisible.' } });
      const tronque = await importer(page, XLSX.slice(0, 400), 'Métré.ods');
      expect(tronque).toMatchObject({ type: 'sheet:import:error', payload: { message: 'Fichier illisible.' } });
      const format = await importer(page, XLSX, 'Métré.pdf');
      expect(format).toMatchObject({ type: 'sheet:import:error', payload: { message: 'Format non pris en charge.' } });

      await envoyer(page, 'document:set-readonly', { readonly: true });
      const refus = await importer(page, XLSX, 'Métré entreprise.xlsx');
      expect(refus).toMatchObject({ type: 'sheet:import:error', payload: { message: 'Classeur en lecture seule.' } });
      await envoyer(page, 'document:set-readonly', { readonly: false });

      await envoyer(page, 'sheet:flush');
      expect(await noms(frame)).toEqual([existante]);
      expect(await recus(page, 'sheet:changes')).toEqual([]);
      expect(await recus(page, 'sheet:imported')).toEqual([]);
    });
  });
}
