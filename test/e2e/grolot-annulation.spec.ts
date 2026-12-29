import type { Frame, Page } from '@playwright/test';
import { appliquer, envoyees, lier, lire, ouvrir, saisir, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/** Ctrl+Z après une écriture de Grolot : seuls les gestes de l'utilisateur se défont. */

const raccourci = async (page: Page, touches: string) => {
  await page.keyboard.press(touches);
  await page.waitForTimeout(900);
};

const annulables = (frame: Frame): Promise<boolean[]> =>
  frame.evaluate(() => {
    const historique = (window as any).AscCommon.History;
    return [historique.Can_Undo(), historique.Can_Redo()];
  });

const cellules = async (page: Page) => {
  const operations = await envoyees(page);
  await viderRecus(page);
  return operations.flatMap((op) => (op.cellules ?? []).map(({ l, c, v }: any) => `${l}${c}=${v}`));
};

const ecrire = (l: string, c: string, contenu: object) => ({
  op: 'cellules.ecrire',
  feuille: 'metre',
  cellules: [{ l, c, t: 'n', ...contenu }],
});

test.describe('Grolot : annuler et rétablir', () => {
  test.describe.configure({ timeout: 240_000 });

  test('ANN-09 : Ctrl+Z défait la saisie, jamais ce qu’un autre vient d’écrire ; Rétablir la refait', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await cellules(page);
    await saisir(page, frame, [1, 1], 'Un');
    await saisir(page, frame, [2, 1], 'Deux');
    expect(await cellules(page)).toEqual(['l2c2=Un', 'l3c2=Deux']);
    const ailleurs = [ecrire('l4', 'c3', { v: '7' }), ecrire('l4', 'c4', { v: '14', f: '=C4*2', s: { b: true } })];
    expect(await appliquer(page, ailleurs)).toBe('sheet:applied');
    await raccourci(page, 'ControlOrMeta+z');
    expect(await cellules(page)).toEqual(['l3c2=Plafonds']);
    // Écrit entre l'annulation et le rétablissement : l'un et l'autre restent possibles.
    expect(await appliquer(page, [ecrire('l4', 'c3', { v: '8' })])).toBe('sheet:applied');
    expect(await annulables(frame)).toEqual([true, true]);
    await cellules(page);
    await raccourci(page, 'ControlOrMeta+Shift+z');
    expect(await cellules(page)).toEqual(['l3c2=Deux']);
    for (let i = 0; i < 4; i += 1) await raccourci(page, 'ControlOrMeta+z');
    expect((await cellules(page)).sort()).toEqual(['l2c2=Peinture des murs', 'l3c2=Plafonds']);
    expect(await lire(frame, 'B2:D4')).toEqual([
      ['Peinture des murs', 'Non commencé', 'Lot 1 – Peinture'],
      ['Plafonds', 'En cours', 'Lot 1 – Peinture'],
      ['Boiseries', '8', '16'],
    ]);
  });

  test('ANN-10 : une ligne insérée ou retirée, une feuille ajoutée ou renommée ailleurs restent, le geste d’ici se défait à sa place', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    for (const operation of [
      { op: 'lignes.inserer', feuille: 'metre', position: 0, ids: ['neuve'] },
      { op: 'lignes.supprimer', feuille: 'metre', ids: ['neuve'] },
      { op: 'feuille.modifier', feuille: 'metre', nom: 'Autre nom' },
      { op: 'feuille.creer', id: 'e', nom: 'E', position: 0, masquee: false, role: 'libre' },
    ]) {
      // Assez court pour ne pas élargir la colonne : l'éditeur en ferait un geste à part.
      await saisir(page, frame, [2, 1], 'Avant');
      const [[saisie]] = (await envoyees(page)).map(({ cellules: envoi }) => envoi as { l: string; v: string }[]);
      await viderRecus(page);
      expect(await appliquer(page, [operation], 'ailleurs')).toBe('sheet:applied');
      const ecran = await lire(frame, 'A1:D5');
      expect(await annulables(frame)).toEqual([true, false]);
      await raccourci(page, 'ControlOrMeta+z');
      const desaccord = (await lire(frame, 'A1:D5')).flatMap((ligne, l) =>
        ligne.flatMap((valeur, c) => (valeur === ecran[l][c] ? [] : [[ecran[l][c], valeur]])),
      );
      const avant = saisie.l === 'l3' ? 'Plafonds' : 'Peinture des murs';
      expect(desaccord, operation.op).toEqual([['Avant', avant]]);
      expect(await cellules(page)).toEqual([`${saisie.l}c2=${avant}`]);
    }
  });

  test('ANN-10 : la ligne du geste retirée ailleurs, il n’y a plus rien à défaire', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await saisir(page, frame, [2, 1], 'Avant');
    await viderRecus(page);
    expect(await appliquer(page, [{ op: 'lignes.supprimer', feuille: 'metre', ids: ['l3'] }], 'ailleurs')).toBe(
      'sheet:applied',
    );
    const ecran = await lire(frame, 'A1:D5');
    expect(await annulables(frame)).toEqual([false, false]);
    await raccourci(page, 'ControlOrMeta+z');
    expect(await lire(frame, 'A1:D5')).toEqual(ecran);
    expect(await envoyees(page)).toEqual([]);
    // Les gestes suivants se défont de nouveau.
    await saisir(page, frame, [2, 1], 'Après');
    await cellules(page);
    const avant = await annulables(frame);
    await raccourci(page, 'ControlOrMeta+z');
    expect([avant, (await cellules(page)).length]).toEqual([[true, false], 1]);
  });

  test('ANN-11 : une ligne insérée ici se retire par Ctrl+Z, ce que Grolot a écrit depuis reste à sa place', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await appliquer(page, [ecrire('l4', 'c4', { v: '6', f: '=SUM(A2:A4)' })]);
    await cellules(page);
    await frame.evaluate(() => {
      const api = (window as any).Asc.editor;
      api.wb.getWorksheet().setSelection(new (window as any).Asc.Range(0, 1, 0, 1));
      api.asc_insertCells((window as any).Asc.c_oAscInsertOptions.InsertRows);
    });
    await page.waitForTimeout(900);
    expect((await envoyees(page))[0]).toMatchObject({ op: 'lignes.inserer', position: 1 });
    await viderRecus(page);
    expect(await appliquer(page, [ecrire('l3', 'c3', { v: '9' })])).toBe('sheet:applied');
    await raccourci(page, 'ControlOrMeta+z');
    const envoi = await envoyees(page);
    expect(envoi.filter(({ op }) => op !== 'cellules.ecrire').map(({ op }) => op)).toEqual(['lignes.supprimer']);
    expect(await lire(frame, 'A2:D4')).toEqual([
      ['1', 'Peinture des murs', 'Non commencé', 'Lot 1 – Peinture'],
      ['2', 'Plafonds', '9', 'Lot 1 – Peinture'],
      ['3', 'Boiseries', 'À vérifier', '6'],
    ]);
    expect(await lire(frame, 'D4', undefined, true)).toEqual([['SUM(A2:A4)']]);
  });

  test('ANN-38 : des fusions que Grolot redit telles quelles laissent rendre la ligne supprimée ici', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const avant = await lire(frame, 'A1:D5');
    await frame.evaluate(() => {
      const api = (window as any).Asc.editor;
      api.wb.getWorksheet().setSelection(new (window as any).Asc.Range(0, 2, 0, 2));
      api.asc_deleteCells((window as any).Asc.c_oAscDeleteOptions.DeleteRows);
    });
    await page.waitForTimeout(900);
    expect((await envoyees(page))[0]).toMatchObject({ op: 'lignes.supprimer', ids: ['l3'] });
    // Un autre avait fusionné deux cases de cette ligne : rien n'en reste, et l'écran n'avait pas d'autre fusion.
    const fusions = { op: 'feuille.modifier', feuille: 'metre', fusions: [] };
    expect(await appliquer(page, [fusions], 'ailleurs')).toBe('sheet:applied');
    expect(await annulables(frame)).toEqual([true, false]);
    await raccourci(page, 'ControlOrMeta+z');
    expect(await lire(frame, 'A1:D5')).toEqual(avant);
  });

  test('ANN-40 : une formule sur plusieurs cases se retire et se refait entière, une ligne ajoutée ailleurs au-dessus d’elle', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const etendues = async () =>
      (await envoyees(page)).flatMap(({ op, cellules: envoi }) =>
        op === 'cellules.ecrire' ? envoi.map(({ l, f, s }: any) => [l, f ?? '', s?.mat ?? '']) : [],
      );
    await viderRecus(page);
    await saisir(page, frame, [1, 5], '=A2:A4');
    expect((await etendues())[0]).toEqual(['l2', '=A2:A4', '3x1d']);
    const neuve = { op: 'lignes.inserer', feuille: 'metre', position: 0, ids: ['neuve'] };
    expect(await appliquer(page, [neuve], 'ailleurs')).toBe('sheet:applied');
    expect(await annulables(frame)).toEqual([true, false]);
    await viderRecus(page);
    await raccourci(page, 'ControlOrMeta+z');
    expect(await etendues()).toEqual(['l2', 'l3', 'l4'].map((ligne) => [ligne, '', '']));
    expect(await lire(frame, 'F1:F6')).toEqual(Array.from({ length: 6 }, () => ['']));
    await viderRecus(page);
    await raccourci(page, 'ControlOrMeta+Shift+z');
    expect(await etendues()).toEqual([
      ['l2', '=A3:A5', '3x1d'],
      ['l3', '=A3:A5', ''],
      ['l4', '=A3:A5', ''],
    ]);
    expect((await lire(frame, 'F1:F6')).flat()).toEqual(
      (await lire(frame, 'A1:A6')).flat().map((v, l) => (l > 1 && l < 5 ? v : '')),
    );
  });

  test('ANN-39 : la ligne rendue par Ctrl+Z, où Grolot remet ce qu’un autre y avait tapé, ne repart plus par Rétablir', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    for (const remis of ['Plafonds', 'D’un autre']) {
      await viderRecus(page);
      await frame.evaluate(() => {
        const api = (window as any).Asc.editor;
        api.wb.getWorksheet().setSelection(new (window as any).Asc.Range(0, 2, 0, 2));
        api.asc_deleteCells((window as any).Asc.c_oAscDeleteOptions.DeleteRows);
      });
      await page.waitForTimeout(900);
      await viderRecus(page);
      await raccourci(page, 'ControlOrMeta+z');
      const [rendue] = (await envoyees(page)).find(({ op }) => op === 'lignes.inserer')!.ids;
      expect(await appliquer(page, [ecrire(rendue, 'c2', { t: 's', v: remis })])).toBe('sheet:applied');
      const ecran = await lire(frame, 'A1:D5');
      expect(ecran[2][1]).toBe(remis);
      await viderRecus(page);
      await raccourci(page, 'ControlOrMeta+Shift+z');
      const retirees = (await envoyees(page)).filter(({ op }) => op === 'lignes.supprimer').map(({ ids }) => ids);
      if (remis === 'Plafonds') {
        expect(retirees).toEqual([[rendue]]);
        await raccourci(page, 'ControlOrMeta+z');
        continue;
      }
      expect(retirees).toEqual([]);
      expect(await lire(frame, 'A1:D5')).toEqual(ecran);
      expect(await annulables(frame)).toEqual([false, false]);
    }
  });

  test('ANN-12 : la ligne ajoutée par « Ajouter une note », ou retirée vide, laisse défaire les gestes d’avant', async ({
    page,
  }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    await saisir(page, frame, [3, 1], 'Avant');
    await cellules(page);
    const note = { op: 'lignes.inserer', feuille: 'metre', position: 1, ids: ['note'], decaler: true };
    expect(await appliquer(page, [note])).toBe('sheet:applied');
    await saisir(page, frame, [1, 1], 'Une note');
    await raccourci(page, 'ControlOrMeta+z');
    await viderRecus(page);
    // Vidée, la note n'a plus lieu d'être : Grolot retire sa ligne.
    expect(await appliquer(page, [{ op: 'lignes.supprimer', feuille: 'metre', ids: ['note'] }])).toBe('sheet:applied');
    expect(await lire(frame, 'B2:B4')).toEqual([['Peinture des murs'], ['Plafonds'], ['Avant']]);
    for (let i = 0; i < 3; i += 1) await raccourci(page, 'ControlOrMeta+z');
    expect(await lire(frame, 'B2:B4')).toEqual([['Peinture des murs'], ['Plafonds'], ['Boiseries']]);
    const envoi = await envoyees(page);
    const retirees = envoi.filter(({ op }) => op === 'lignes.supprimer').flatMap(({ ids }) => ids);
    expect(retirees).toEqual(envoi.filter(({ op }) => op === 'lignes.inserer').flatMap(({ ids }) => ids));
  });

  test('ANN-29 : une ligne ou une colonne supprimée puis rendue dit laquelle elle était', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const retirer = (option: string, [ligne, colonne]: [number, number]) =>
      frame.evaluate(
        ([l, c, nom]) => {
          const { editor: api, Range, c_oAscDeleteOptions: options } = (window as any).Asc;
          api.wb.getWorksheet().setSelection(new Range(c, l, c, l));
          api.asc_deleteCells(options[nom]);
        },
        [ligne, colonne, option] as const,
      );
    for (const [option, place, id, supprimer, inserer] of [
      ['DeleteRows', [2, 0], 'l3', 'lignes.supprimer', 'lignes.inserer'],
      ['DeleteColumns', [0, 1], 'c2', 'colonnes.supprimer', 'colonnes.inserer'],
    ] as const) {
      await viderRecus(page);
      await retirer(option, [...place]);
      await page.waitForTimeout(900);
      expect((await envoyees(page)).find(({ op }) => op === supprimer)).toMatchObject({ ids: [id] });
      // Défaite, refaite puis défaite : chaque fois, celle d'avant.
      let connue: string = id;
      for (const touches of ['z', 'Shift+z', 'z']) {
        await viderRecus(page);
        await raccourci(page, `ControlOrMeta+${touches}`);
        const envoi = await envoyees(page);
        if (touches === 'Shift+z') {
          expect(envoi.find(({ op }) => op === supprimer)).toMatchObject({ ids: [connue] });
          continue;
        }
        const { ids, rendues } = envoi.find(({ op }) => op === inserer) as any;
        expect(rendues).toEqual({ [ids[0]]: connue });
        [connue] = ids;
      }
    }
    expect(await lire(frame, 'A3:B3')).toEqual([['2', 'Plafonds']]);
  });
});
