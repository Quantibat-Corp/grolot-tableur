import type { Frame, Page } from '@playwright/test';
import {
  appliquer,
  envoyees,
  feuilleNeuve,
  FICHIER_VIDE,
  lierA,
  ouvrir,
  viderRecus,
  type Feuille,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx, toBase64 } from './lib/ooxml';

/** Hauteurs et largeurs : ce que l'utilisateur change part, ce que Grolot envoie se pose, rien ne dérive à l'aller-retour. */

const HAUTE = 40;
const LARGE = 25;

function classeur(): Feuille[] {
  const feuille = feuilleNeuve('Un', 'u', 0, { '2:1': { t: 'n', v: '5' } });
  feuille.lignes[1].h = HAUTE;
  feuille.colonnes[1].w = LARGE;
  return [feuille];
}

/** Joue un geste dans la feuille affichée et rend ce qui part vers Grolot. */
async function agir(page: Page, frame: Frame, geste: (ws: any, win: any) => void): Promise<any[]> {
  await frame.evaluate((corps) => {
    const win = window as any;
    win.AscCommon.History.Create_NewPoint();
    new Function('ws', 'win', `(${corps})(ws, win)`)(win.Asc.editor.wbModel.getActiveWs(), win);
    win.Asc.editor.wb.getWorksheet().changeWorksheet?.('update');
  }, String(geste));
  return partis(page);
}

async function partis(page: Page): Promise<any[]> {
  await page.waitForTimeout(700);
  const operations = await envoyees(page);
  await viderRecus(page);
  return operations;
}

const defaire = async (page: Page, frame: Frame) => {
  await frame.evaluate(() => (window as any).Asc.editor.asc_Undo());
  return partis(page);
};

const mesures = (frame: Frame) =>
  frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    return {
      hauteurs: [0, 1, 2, 3].map((l) => ws.getRowHeight(l)),
      masquees: [0, 1, 2, 3].map((l) => ws.getRowHidden(l)),
      largeurs: [0, 1, 2].map((c) => ws.getColWidth(c)),
    };
  });

/** Gras et fond de la case de la première colonne, par ligne. */
const formes = (frame: Frame, lignes: number[]) =>
  frame.evaluate((rangs) => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    return rangs.map((l) => {
      const case_ = ws.getRange3(l, 0, l, 0);
      return [Boolean(case_.getFont()?.b), case_.getFillColor()?.getRgb?.() ?? null];
    });
  }, lignes);

test.describe('Grolot : hauteurs et largeurs', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const [nom, fichier] of [
    ['créé dans Grolot', FICHIER_VIDE],
    ['venu d’un fichier', { fileName: 'a.xlsx', b64: toBase64(buildXlsx({ rows: [['a'], ['b']] })) }],
  ] as const)
    test(`TAI-01 : une hauteur changée part, et revient avec Ctrl+Z ; classeur ${nom}`, async ({ page }) => {
      const frame = await ouvrir(page, fichier);
      await lierA(page, classeur());
      expect((await partis(page)).filter(({ op }) => op.endsWith('.modifier'))).toEqual([]);
      const depart = await mesures(frame);
      expect(depart.hauteurs[1]).toBe(HAUTE);
      expect(await agir(page, frame, (ws) => ws.setRowHeight(55, 3, 3, true))).toEqual([
        { op: 'ligne.modifier', ligne: 'ul4', hauteur: 55 },
      ]);
      expect(await defaire(page, frame)).toEqual([{ op: 'ligne.modifier', ligne: 'ul4', hauteur: null }]);
      // Une ligne retirée puis rendue revient avec sa hauteur.
      await agir(page, frame, (ws) => ws.removeRows(1, 1));
      const rendue = await defaire(page, frame);
      expect(rendue.find(({ op }) => op === 'ligne.modifier')).toMatchObject({ hauteur: HAUTE });
      expect((await mesures(frame)).hauteurs).toEqual(depart.hauteurs);
    });

  test('TAI-02 : une largeur envoyée puis reçue ne grandit pas, et la taille d’origine se rend', async ({ page }) => {
    const frame = await ouvrir(page, FICHIER_VIDE);
    await lierA(page, classeur());
    await partis(page);
    const depart = await mesures(frame);
    let [envoi] = await agir(page, frame, (ws) => ws.setColWidth(30, 2, 2));
    expect(envoi).toMatchObject({ op: 'colonne.modifier', colonne: 'uc3' });
    const { largeurs } = await mesures(frame);
    for (let tour = 0; tour < 3; tour += 1) {
      expect(await appliquer(page, [envoi])).toBe('sheet:applied');
      expect((await mesures(frame)).largeurs[2]).toBeCloseTo(largeurs[2], 6);
      expect(await partis(page)).toEqual([]);
    }
    const origine = [
      { op: 'colonne.modifier', colonne: 'uc3', largeur: null },
      { op: 'ligne.modifier', ligne: 'ul2', hauteur: null },
    ];
    expect(await appliquer(page, origine)).toBe('sheet:applied');
    const rendues = await mesures(frame);
    expect(rendues.largeurs[2]).toBe(depart.largeurs[2]);
    expect(rendues.hauteurs[1]).toBe(depart.hauteurs[0]);
    expect(await partis(page)).toEqual([]);
  });

  test('TAI-03 : une ligne ajoutée par Grolot sous une ligne grasse, haute et masquée ne lui ressemble pas', async ({
    page,
  }) => {
    const frame = await ouvrir(page, FICHIER_VIDE);
    await lierA(page, classeur());
    await agir(page, frame, (ws, win) => {
      const titre = ws.getRange3(1, 0, 1, 2);
      titre.setBold(true);
      titre.setFillColor(new win.AscCommonExcel.RgbColor(0xff0000));
      ws.setRowHidden(true, 1, 1);
    });
    const { hauteurs } = await mesures(frame);
    expect(await appliquer(page, [{ op: 'lignes.inserer', feuille: 'u', position: 2, ids: ['neuve'] }])).toBe(
      'sheet:applied',
    );
    expect(await formes(frame, [1, 2, 3])).toEqual([
      [true, 0xff0000],
      [false, null],
      [false, null],
    ]);
    const apres = await mesures(frame);
    expect(apres.masquees).toEqual([false, true, false, false]);
    expect(apres.hauteurs[2]).toBe(hauteurs[0]);
    expect(await partis(page)).toEqual([]);
  });

  test('TAI-04 : une ligne cachée par un filtre ne part pas masquée, une ligne masquée à la main le reste', async ({
    page,
  }) => {
    const frame = await ouvrir(page, FICHIER_VIDE);
    const feuille = feuilleNeuve('Un', 'u', 0, {
      '1:1': { t: 's', v: 'Niveau' },
      '2:1': { t: 's', v: 'RDC' },
      '3:1': { t: 's', v: 'R+1' },
      '4:1': { t: 's', v: 'RDC' },
    });
    await lierA(page, [feuille]);
    await partis(page);
    const filtrer = (valeur: string | null) =>
      frame.evaluate((choix) => {
        const { Asc, AscCommonExcel } = window as any;
        const api = Asc.editor;
        if (choix === null) return api.asc_clearFilter();
        api.asc_addAutoFilter(null, api.asc_getAddFormatTableOptions('A1:A4'));
        const options = new Asc.AutoFiltersOptions();
        options.asc_setCellId('A1');
        options.asc_setValues(
          ['RDC', 'R+1'].map((niveau) => {
            const element = new AscCommonExcel.AutoFiltersOptionsElements();
            element.asc_setVal(niveau);
            element.asc_setText(niveau);
            element.asc_setVisible(niveau === choix);
            return element;
          }),
        );
        const filtre = new Asc.AutoFilterObj();
        filtre.asc_setType(Asc.c_oAscAutoFilterTypes.Filters);
        options.asc_setFilterObj(filtre);
        api.asc_applyAutoFilter(options);
      }, valeur);
    await filtrer('RDC');
    expect((await mesures(frame)).masquees).toEqual([false, false, true, false]);
    expect((await partis(page)).filter(({ op }) => op === 'ligne.modifier')).toEqual([]);
    // Un changement reçu pendant le filtre ne la rend pas masquée non plus.
    expect(await appliquer(page, [{ op: 'lignes.inserer', feuille: 'u', position: 4, ids: ['neuve'] }])).toBe(
      'sheet:applied',
    );
    expect(await partis(page)).toEqual([]);
    await filtrer(null);
    expect((await mesures(frame)).masquees).toEqual([false, false, false, false]);
    expect(await partis(page)).toEqual([]);
    expect(await agir(page, frame, (ws) => ws.setRowHidden(true, 1, 1))).toEqual([
      { op: 'ligne.modifier', ligne: 'ul2', masquee: true },
    ]);
  });
});
