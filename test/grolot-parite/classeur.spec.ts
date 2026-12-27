// Synchronisation du classeur Métré et Chiffrage avec l'API (docs/grolot/parite-tableur.md, famille CLA).
// Régression couverte : boucle infinie à l'ouverture du classeur (tableur 1.0.13).
import { expect, test } from './banc';
import { assurerFeuilleLibre, classeurEnregistre, ecrireParGrolot } from './lib/api';

/** Texte de toutes les cellules enregistrées d'une feuille du classeur. */
// Les saisies libres se font sur la feuille Libre, ajoutée par le banc : Métré et Chiffrage sont tenues par Grolot, qui réécrit
// toute cellule hors de leurs colonnes.
const LIBRE = 'Libre';

const valeurs = (classeur: any, feuille: string): string[] =>
  (classeur?.feuilles ?? [])
    .filter((f: any) => f.nom === feuille)
    .flatMap((f: any) => (f.cellules ?? []).map((c: any) => String(c.v ?? '')));

test.describe.serial('Classeur Métré et Chiffrage', () => {
  // Les scénarios suivants n'ont de sens que si le classeur s'ouvre (CLA-01).
  let ouvert = false;
  test.beforeEach(async ({ banc }, info) => {
    if (info.title.startsWith('CLA-01')) return;
    // CLA-25 regarde les feuilles d'un classeur tel que Grolot le crée.
    if (ouvert && !info.title.startsWith('CLA-25')) await assurerFeuilleLibre(banc.etude, LIBRE);
    if (ouvert) return;
    info.annotations.push({ type: 'dépend de CLA-01', description: 'le classeur ne s’ouvre pas' });
    test.skip(true, 'le classeur ne s’ouvre pas (CLA-01)');
  });

  test('CLA-01 Le classeur s’ouvre sur le Métré d’une étude commencée, sans boucle ni erreur', async ({
    bureau,
    banc,
  }) => {
    const debut = Date.now();
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    expect(Date.now() - debut).toBeLessThan(60_000);
    await expect(bureau.page.getByText('Le classeur n’a pas pu s’ouvrir')).toHaveCount(0);
    const nom = await e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName());
    expect(nom).toBe('Métré');
    await e.attendreCalme();
    ouvert = true;
  });

  test('CLA-25 Rouvert, un classeur sans cadre ne montre et n’enregistre que ses feuilles', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.attendreCalme();
    const montrees = await e.frame.evaluate(() => {
      const api = (window as any).Asc.editor;
      return Array.from({ length: api.asc_getWorksheetsCount() }, (_, i) => api.asc_getWorksheetName(i));
    });
    const enregistrees = (await classeurEnregistre(banc.etude)).feuilles.map((f: any) => f.nom);
    expect(montrees).toEqual(enregistrees);
    expect(enregistrees[0]).toBe('Métré');
    expect(enregistrees).toContain('Chiffrage');
    expect(enregistrees.every((nom: string) => /^(Métré|Chiffrage|À prévoir)/.test(nom))).toBe(true);
  });

  test('CLA-02 Une saisie dans le classeur est enregistrée dans Grolot', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const nom = LIBRE;
    const marque = `Parité ${Date.now().toString(36)}`;
    const t0 = Date.now();
    await e.cliquer('H3');
    await e.taper(marque);
    await e.touche('Enter');
    await e.attendreEnregistrement(t0);
    expect(valeurs(await classeurEnregistre(banc.etude), nom)).toContain(marque);
  });

  test('CLA-03 Le classeur reste ouvert du Métré au Chiffrage', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await bureau.page.getByText('Chiffrage', { exact: true }).filter({ visible: true }).first().click();
    await bureau.page.waitForURL(/\/chiffrage/);
    await expect
      .poll(() => e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName()), {
        timeout: 15_000,
      })
      .toBe('Chiffrage');
    expect(e.frame.isDetached()).toBe(false);
  });

  test('CLA-04 Une ligne insérée dans le classeur est enregistrée et la saisie suit', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const nom = LIBRE;
    const avant = (await classeurEnregistre(banc.etude)).feuilles.find((f: any) => f.nom === nom).lignes.length;
    const t0 = Date.now();
    await e.menu({ cellule: 'H3' }, 'Insérer 1 ligne au-dessus');
    await e.attendreEnregistrement(t0);
    const apres = (await classeurEnregistre(banc.etude)).feuilles.find((f: any) => f.nom === nom).lignes.length;
    expect(apres).toBe(avant + 1);
  });

  test('CLA-05 Rouvert, le classeur montre la saisie enregistrée', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const textes = await e.frame.evaluate(() => {
      const m = (window as any).Asc.editor.wb.getWorksheet().model;
      const out: string[] = [];
      for (let r = 0; r < 10; r++) out.push(m.getCell3(r, 7).getValueWithFormat());
      return out;
    });
    expect(textes.some((t: string) => t.startsWith('Parité '))).toBe(true);
  });

  const feuilleActive = (e: any) =>
    e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName());

  test('CLA-06 Ajouter une feuille demande son nom ; sans nom valable, rien n’est créé', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    const hote = e.frame.parentFrame()!;
    const nombre = () => e.frame.evaluate(() => (window as any).Asc.editor.asc_getWorksheetsCount());
    const avant = await nombre();
    const dialogue = hote.locator('#grolot-nom-feuille');
    await e.frame.locator('#status-btn-addtab').click();
    await expect(dialogue).toBeVisible();
    await expect(dialogue.getByRole('button', { name: 'Ajouter' })).toBeDisabled();
    await dialogue.getByRole('button', { name: 'Annuler' }).click();
    await expect(dialogue).toHaveCount(0);
    expect(await nombre()).toBe(avant);

    await e.frame.locator('#status-btn-addtab').click();
    // Le champ est vidé à l'ouverture : on attend le dialogue avant de taper.
    await expect(dialogue.locator('input')).toBeVisible();
    await dialogue.locator('input').fill('MÉTRÉ');
    await expect(dialogue.getByText('Une feuille porte déjà ce nom.')).toBeVisible();
    await expect(dialogue.getByRole('button', { name: 'Ajouter' })).toBeDisabled();
    const t0 = Date.now();
    await dialogue.locator('input').fill('Menuiseries');
    await dialogue.locator('input').press('Enter');
    await expect(dialogue).toHaveCount(0);
    await expect.poll(() => feuilleActive(e), { timeout: 10_000 }).toBe('Menuiseries');
    await e.attendreEnregistrement(t0);
    const enregistree = (await classeurEnregistre(banc.etude)).feuilles.find((f: any) => f.nom === 'Menuiseries');
    expect([enregistree?.role, enregistree?.onglet]).toEqual(['libre', 'metre']);
  });

  test('CLA-07 Les noms des feuilles de l’autre onglet sont grisés', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    const couleur = (nom: string) =>
      e.frame.locator(`#statusbar_bottom li[data-label="${nom}"] > span`).evaluate((n) => getComputedStyle(n).color);
    await expect.poll(() => couleur('Chiffrage'), { timeout: 10_000 }).toBe('rgb(138, 138, 138)');
    expect(await couleur('Menuiseries')).not.toBe('rgb(138, 138, 138)');
  });

  test('CLA-08 Ouvrir une feuille du Chiffrage fait suivre l’onglet, et le Métré rouvre sa dernière feuille', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille('Menuiseries');
    await e.allerFeuille('Chiffrage');
    await bureau.page.waitForURL(/\/chiffrage/);
    await bureau.page.getByText('Métré', { exact: true }).filter({ visible: true }).first().click();
    await bureau.page.waitForURL(/\/metre/);
    await expect.poll(() => feuilleActive(e), { timeout: 15_000 }).toBe('Menuiseries');
  });

  test('CLA-09 Une colonne élargie à la saisie est enregistrée ; Métré naît avec une désignation de 48', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const t0 = Date.now();
    await e.cliquer('K5');
    await e.taper('m2');
    await e.touche('Enter');
    await e.cliquer('J5');
    await e.taper('Fourniture et pose de plaques de plâtre hydrofuges');
    await e.touche('Enter');
    await e.attendreEnregistrement(t0);
    const classeur = await classeurEnregistre(banc.etude);
    const feuille = (nom: string) => (classeur?.feuilles ?? []).find((f: any) => f.nom === nom);
    const colonneJ = (feuille(LIBRE)?.colonnes ?? []).find((c: any) => c.p === 9);
    expect(colonneJ?.w ?? 0).toBeGreaterThan(30);
    expect(colonneJ?.w ?? 0).toBeLessThan(50);
    const designation = (feuille('Métré')?.colonnes ?? []).find((c: any) => c.role === 'designation');
    expect(designation?.w).toBe(48);
  });

  test('CLA-10 Une formule anglaise posée par Grolot (décimal, virgules) est lue dans l’éditeur français', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.attendreCalme();
    await bureau.quitter(banc.etude);
    // A1 de la feuille libre : Grolot (un agent) y pose une formule enregistrée en anglais.
    await ecrireParGrolot(banc.etude, LIBRE, 0, 0, { t: 'n', v: '', f: '=ROUND(SUM(7.02,19.28),2)*1.5' });
    const rouvert = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await rouvert.allerFeuille(LIBRE);
    const lue = await rouvert.cellule('A1');
    expect(lue.formule).toBe('=ROUND(SUM(7.02,19.28),2)*1.5');
    expect(Number(lue.valeur)).toBeCloseTo(39.45, 10);
    // Les réglages de langue de l'utilisateur sont rendus : une saisie française se lit toujours en français.
    const t0 = Date.now();
    await rouvert.cliquer('B1');
    await rouvert.taper('=A1*0,5');
    await rouvert.touche('Enter');
    await rouvert.attendreEnregistrement(t0);
    expect(Number((await rouvert.cellule('B1')).valeur)).toBeCloseTo(19.725, 10);
  });

  /** Cellule enregistrée de la feuille libre, par position (ligne, colonne comptées depuis 0). */
  const enregistree = async (etude: string, ligne: number, colonne: number): Promise<any> => {
    const feuille = (await classeurEnregistre(etude)).feuilles.find((f: any) => f.nom === LIBRE);
    const l = feuille.lignes.find((x: any) => x.p === ligne)?.id;
    const c = feuille.colonnes.find((x: any) => x.p === colonne)?.id;
    return feuille.cellules.find((x: any) => x.l === l && x.c === c);
  };

  /** Sélectionne une plage dans la feuille affichée par l'éditeur (colonnes et lignes comptées depuis 0). */
  const selectionner = (e: any, c1: number, r1: number, c2 = c1, r2 = r1) =>
    e.frame.evaluate(
      ([a, b, c, d]: number[]) => {
        const w = window as any;
        w.Asc.editor.wb.getWorksheet().setSelection(new w.Asc.Range(a, b, c, d));
      },
      [c1, r1, c2, r2],
    );

  test('CLA-11 Bordure, soulignement, barré et alignement vertical sont enregistrés puis rendus', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const t0 = Date.now();
    await e.cliquer('A12');
    await e.taper('Total lot');
    await e.touche('Enter');
    await selectionner(e, 0, 11);
    // Mêmes appels que les boutons Bordures, Souligné, Barré et Aligner en haut de la barre d'outils.
    await e.frame.evaluate(() => {
      const w = window as any;
      const api = w.Asc.editor;
      const bordures: unknown[] = [];
      bordures[w.Asc.c_oAscBorderOptions.Bottom] = new w.Asc.asc_CBorder(
        w.Asc.c_oAscBorderStyles.Thick,
        new w.Asc.asc_CColor(255, 0, 0),
      );
      api.asc_setCellBorders(bordures);
      api.asc_setCellUnderline(true);
      api.asc_setCellStrikeout(true);
      api.asc_setCellVertAlign(w.Asc.c_oAscVAlign.Top);
    });
    await e.attendreEnregistrement(t0);
    expect((await enregistree(banc.etude, 11, 0))?.s).toMatchObject({
      u: true,
      st: true,
      va: 'top',
      bd: { b: ['thick', 'FF0000'] },
    });
    await bureau.quitter(banc.etude);
    const rouvert = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await rouvert.allerFeuille(LIBRE);
    const xf = await rouvert.frame.evaluate(() => {
      let lu: any = null;
      (window as any).Asc.editor.wb.getWorksheet().model._getCell(11, 0, (c: any) => (lu = c.xfs));
      return { bas: lu?.border?.b?.s, u: lu?.font?.u, barre: lu?.font?.s, va: lu?.align?.ver };
    });
    expect(xf).toEqual({ bas: 13, u: 3, barre: true, va: 4 });
  });

  test('CLA-12 Une note et un lien posés dans le classeur sont enregistrés puis rendus', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const t0 = Date.now();
    await e.cliquer('B12');
    await e.taper('Voir notice');
    await e.touche('Enter');
    await selectionner(e, 0, 11);
    await e.frame.evaluate(() => {
      const w = window as any;
      const note = new w.Asc.asc_CCommentData();
      note.asc_putText('Quantité à revoir');
      note.asc_putUserName('Banc');
      note.asc_putCol(0);
      note.asc_putRow(11);
      note.asc_putDocumentFlag(false);
      w.Asc.editor.asc_addComment(note);
    });
    await selectionner(e, 1, 11);
    await e.frame.evaluate(() => {
      const w = window as any;
      const lien = new w.Asc.asc_CHyperlink();
      lien.asc_setType(w.Asc.c_oAscHyperlinkType.WebLink);
      lien.asc_setHyperlinkUrl('https://exemple.fr/notice');
      lien.asc_setText('Voir notice');
      w.Asc.editor.asc_insertHyperlink(lien);
    });
    await e.attendreEnregistrement(t0);
    expect((await enregistree(banc.etude, 11, 0))?.n).toBe('Quantité à revoir');
    expect((await enregistree(banc.etude, 11, 1))?.h).toBe('https://exemple.fr/notice');
    await bureau.quitter(banc.etude);
    const rouvert = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await rouvert.allerFeuille(LIBRE);
    const lu = await rouvert.frame.evaluate(() => {
      const m = (window as any).Asc.editor.wb.getWorksheet().model;
      return {
        notes: m.aComments.filter((c: any) => c.nRow === 11 && c.nCol === 0).map((c: any) => c.asc_getText()),
        liens: m.hyperlinkManager
          .getAll()
          .filter((h: any) => h.bbox.r1 === 11 && h.bbox.c1 === 1)
          .map((h: any) => h.data.Hyperlink),
      };
    });
    expect(lu).toEqual({ notes: ['Quantité à revoir'], liens: ['https://exemple.fr/notice'] });
  });

  test('CLA-13 Fusion, volets figés et lignes groupées sont enregistrés puis rendus', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const t0 = Date.now();
    await e.cliquer('A15');
    await e.taper('Lot 02 Peinture');
    await e.touche('Enter');
    await e.selectionner('A15:C15');
    await e.frame.locator('#slot-btn-merge button').first().click();
    await e.menu({ cellule: 'B3' }, 'Figer les volets');
    await selectionner(e, 0, 16, 16383, 17);
    await e.frame.evaluate(() => (window as any).Asc.editor.asc_group(true));
    await e.attendreEnregistrement(t0);
    const feuille = (await classeurEnregistre(banc.etude)).feuilles.find((f: any) => f.nom === LIBRE);
    const p = (cle: 'lignes' | 'colonnes', id: string) => feuille[cle].find((x: any) => x.id === id)?.p;
    expect(
      feuille.fusions.map((f: any) => [p('lignes', f.l1), p('colonnes', f.c1), p('lignes', f.l2), p('colonnes', f.c2)]),
    ).toContainEqual([14, 0, 14, 2]);
    expect(feuille.volets).toEqual({ l: 2, c: 1 });
    expect(feuille.lignes.filter((l: any) => l.o === 1).map((l: any) => l.p)).toEqual([16, 17]);
    await bureau.quitter(banc.etude);
    const rouvert = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await rouvert.allerFeuille(LIBRE);
    expect(await rouvert.fusions()).toContain('A15:C15');
    const lu = await rouvert.frame.evaluate(() => {
      const m = (window as any).Asc.editor.wb.getWorksheet().model;
      const coin = m.sheetViews[0].pane?.topLeftFrozenCell;
      const niveau = (r: number) => {
        let o = 0;
        m._getRowNoEmpty(r, (row: any) => (o = row?.getOutlineLevel() ?? 0));
        return o;
      };
      return { volets: coin ? [coin.getRow0(), coin.getCol0()] : null, plan: [15, 16, 17, 18].map(niveau) };
    });
    expect(lu).toEqual({ volets: [2, 1], plan: [0, 1, 1, 0] });
  });

  test('CLA-14 Trier le Métré est refusé avec son motif ; la feuille libre se trie', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    const hote = e.frame.parentFrame()!;
    await e.allerFeuille('Métré');
    await e.menuChemin({ cellule: 'B2' }, ['Trier', 'Croissant']);
    await expect(hote.locator('#grolot-refus[role="alert"]')).toContainText(
      'Tri impossible : feuille tenue par Grolot.',
    );
    await hote.locator('#grolot-refus button[aria-label="Fermer"]').click();
    await expect(hote.locator('#grolot-refus')).toHaveCount(0);
    await e.allerFeuille(LIBRE);
    await e.saisir('M1', [['b'], ['a']]);
    await e.menuChemin({ cellule: 'M1' }, ['Trier', 'Croissant']);
    await expect(hote.locator('#grolot-refus')).toHaveCount(0);
    expect([await e.affiche('M1'), await e.affiche('M2')]).toEqual(['a', 'b']);
  });

  test('CLA-15 Supprimer la feuille Métré est refusé avec le motif de Grolot', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    const hote = e.frame.parentFrame()!;
    const nombre = () => e.frame.evaluate(() => (window as any).Asc.editor.asc_getWorksheetsCount());
    const avant = await nombre();
    // Appel du menu de l'onglet (Supprimer), après sa confirmation.
    await e.frame.evaluate(() => {
      const api = (window as any).Asc.editor;
      for (let i = 0; i < api.asc_getWorksheetsCount(); i++)
        if (api.asc_getWorksheetName(i) === 'Métré') api.asc_deleteWorksheet([i]);
    });
    await expect(hote.locator('#grolot-refus')).toContainText('Feuille tenue par Grolot.');
    expect(await nombre()).toBe(avant);
  });

  test('CLA-40 Une erreur réparée à l’écran l’est aussi dans Grolot, sans passer pour une saisie', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const taper = async (ref: string, texte: string) => {
      const t0 = Date.now();
      await e.cliquer(ref);
      await e.taper(texte);
      await e.touche('Enter');
      await e.attendreEnregistrement(t0);
    };
    await taper('H15', '10');
    await taper('J15', '=H15/I15');
    expect(await enregistree(banc.etude, 14, 9)).toMatchObject({ t: 'e', v: '#DIV/0!', f: '=H15/I15' });
    const { version } = await classeurEnregistre(banc.etude);
    await taper('I15', '4');
    await expect.poll(() => enregistree(banc.etude, 14, 9)).toMatchObject({ t: 'n', v: '2.5', f: '=H15/I15' });
    // Une version pour la saisie, aucune pour le résultat.
    expect((await classeurEnregistre(banc.etude)).version).toBe(version + 1);
  });

  test('CLA-44 Un changement venu de Grolot laisse ouvert le menu du clic droit', async ({ bureau, banc }) => {
    test.setTimeout(150_000);
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    await ecrireParGrolot(banc.etude, LIBRE, 20, 0, { t: 's', v: 'écrit ailleurs' });
    await e.cliquer('C18', { bouton: 'right' });
    const entree = e.frame.getByText('Insérer 1 ligne au-dessus', { exact: true }).filter({ visible: true });
    await expect(entree).toHaveCount(1);
    // La page relit le classeur au retour sur la fenêtre, une fois par 30 s au plus.
    await expect
      .poll(
        async () => {
          await e.page.evaluate(() => window.dispatchEvent(new Event('focus')));
          return e.affiche('A21');
        },
        { timeout: 60_000, intervals: [2000] },
      )
      .toBe('écrit ailleurs');
    await expect(entree).toHaveCount(1);
    await e.touche('Escape');
  });
});
