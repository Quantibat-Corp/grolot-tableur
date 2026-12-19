import type { Frame, Page } from '@playwright/test';
import { buildXlsx, toBase64 } from './lib/ooxml';
import { expect, test } from './lib/l0';

/**
 * Classeur seul de Grolot (Métré et Chiffrage sans panneau) dans l'éditeur réel : la page de démo joue la page
 * hôte. Module de la rangée du titre (host:module), entrées de l'hôte en tête du clic droit (sheet:context,
 * host:context-items) et listes de validation des feuilles liées (sheet:bind, feuille.modifier { validations }).
 * Les captures vont dans GROLOT_CAPTURES quand la variable est posée.
 */
const CAPTURES = process.env.GROLOT_CAPTURES;

const STATUTS = ['Non commencé', 'En cours', 'À vérifier', 'Validé, relu', 'L’entreprise « Dupont »', 'Bloqué'];
const LOTS = ['Lot 1 – Peinture', 'Lot 2 – Sols', 'L’annexe'];
const XLSX_B64 = toBase64(
  buildXlsx({
    rows: [
      ['N°', 'Désignation', 'Statut', 'Lot'],
      ['1', 'Peinture des murs', 'Non commencé', 'Lot 1 – Peinture'],
      ['2', 'Plafonds', 'En cours', 'Lot 1 – Peinture'],
      ['3', 'Boiseries', 'À vérifier', 'Lot 2 – Sols'],
    ],
  }),
);

const ENTREES_CELLULE = [
  { id: 'reperage', label: 'Ouvrir dans le repérage' },
  { id: 'pieces', label: 'Ouvrir les pièces (3)' },
  { id: 'plans', label: 'Corriger les plans…' },
  {
    id: 'note',
    label: 'Ajouter une note',
    children: [
      { id: 'note-generale', label: 'Note générale' },
      { id: 'note-interface', label: 'Interface entre lots' },
    ],
  },
];

const MODULE = {
  selectors: [
    {
      id: 'scenario',
      label: 'Scénario',
      items: [
        { id: 'a', label: 'Scénario A' },
        { id: 'b', label: 'Scénario B' },
      ],
      current: 'a',
    },
  ],
  actions: [{ id: 'remplir', label: 'Remplir les DPGF de l’acheteur', tone: 'primary' }],
  menu: {
    label: 'Autres actions du chiffrage',
    items: [
      { id: 'export-acheteur', label: 'Exporter le DPGF de l’acheteur' },
      { id: 'export-excel', label: 'Exporter le DPGF Grolot (Excel)' },
      { separator: true },
      { id: 'verrouiller', label: 'Verrouiller comme offre finale', disabled: true },
    ],
  },
};

type Recu = { id?: string; type: string; payload: any };

/** Page hôte : envoi d'un message au tableur avec sa réponse, messages reçus, réponse au clic droit. */
async function hote(page: Page): Promise<void> {
  await page.evaluate(() => {
    const w = window as any;
    const cadre = document.getElementById('editorFrame') as HTMLIFrameElement;
    w.__recus = [];
    w.__entrees = null;
    const attentes = new Map<string, (m: any) => void>();
    let n = 0;
    window.addEventListener('message', (event) => {
      const m = event.data;
      if (!m || typeof m.type !== 'string' || event.source !== cadre.contentWindow) return;
      w.__recus.push(m);
      if (m.id && attentes.has(m.id)) {
        attentes.get(m.id)!(m);
        attentes.delete(m.id);
      }
      if (m.type === 'sheet:context' && w.__entrees !== null) {
        const items = w.__entrees;
        setTimeout(
          () =>
            cadre.contentWindow!.postMessage(
              { type: 'host:context-items', payload: { requestId: m.payload.requestId, items } },
              location.origin,
            ),
          w.__retard ?? 20,
        );
      }
    });
    w.__envoyer = (type: string, payload: unknown) =>
      new Promise((fin) => {
        const id = `hote-${++n}`;
        attentes.set(id, fin);
        cadre.contentWindow!.postMessage({ id, type, payload }, location.origin);
      });
  });
}

const envoyer = (page: Page, type: string, payload: unknown = {}) =>
  page.evaluate(([t, p]) => (window as any).__envoyer(t, p), [type, payload] as const);
const recus = (page: Page, type: string): Promise<Recu[]> =>
  page.evaluate(
    (t) =>
      (window as any).__recus
        .filter((m: Recu) => m.type === t)
        .map((m: Recu) => ({ type: m.type, payload: m.payload })),
    type,
  );
const viderRecus = (page: Page) => page.evaluate(() => ((window as any).__recus = []));

function editeur(page: Page): Frame {
  const frame = page.frames().find((f) => f.name() === 'frameEditor');
  if (!frame) throw new Error('Éditeur introuvable');
  return frame;
}

async function ouvrir(page: Page): Promise<Frame> {
  await page.goto('/embed-demo.html');
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  await hote(page);
  await page.evaluate(async (b64) => {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    await post('document:open-buffer', { fileName: 'Classeur.xlsx', buffer: bytes.buffer, readonly: false });
  }, XLSX_B64);
  await expect
    .poll(() => page.evaluate(() => Boolean(window.__ooFrames.readyEditor())), { timeout: 60_000 })
    .toBe(true);
  await page.waitForTimeout(800);
  return editeur(page);
}

/** Classeur lié : la feuille du fichier devient la feuille Métré de Grolot, ses lignes l1…l4, ses colonnes c1…c4. */
async function lier(page: Page, frame: Frame, validations: unknown[]): Promise<string> {
  const nom = await frame.evaluate(() => (window as any).Asc.editor.wbModel.getActiveWs().getName());
  const lignes = [0, 1, 2, 3].map((p) => ({ id: `l${p + 1}`, p, ps: p, h: null, m: false }));
  const colonnes = [0, 1, 2, 3].map((p) => ({ id: `c${p + 1}`, p, ps: p, w: null, m: false }));
  const valeurs = [
    ['N°', 'Désignation', 'Statut', 'Lot'],
    ['1', 'Peinture des murs', 'Non commencé', 'Lot 1 – Peinture'],
    ['2', 'Plafonds', 'En cours', 'Lot 1 – Peinture'],
    ['3', 'Boiseries', 'À vérifier', 'Lot 2 – Sols'],
  ];
  const cellules = valeurs.flatMap((ligne, r) =>
    ligne.map((v, c) => ({ l: `l${r + 1}`, c: `c${c + 1}`, t: /^\d+$/.test(v) ? 'n' : 's', v })),
  );
  const instantane = {
    id: 'classeur',
    version: 1,
    feuilles: [
      { id: 'metre', nom, position: 0, masquee: false, role: 'metre', lignes, colonnes, cellules, validations },
    ],
  };
  await envoyer(page, 'sheet:bind', { instantane });
  await page.waitForTimeout(500);
  return nom;
}

/** Point d'une cellule à l'écran, calculé par l'éditeur. */
async function point(page: Page, frame: Frame, ligne: number, colonne: number) {
  const local = await frame.evaluate(
    ([l, c]) => {
      const ws = (window as any).Asc.editor.wb.getWorksheet();
      const coord = ws.getCellCoord(c, l);
      const canevas = document.getElementById('ws-canvas')!.getBoundingClientRect();
      return { x: canevas.left + coord._x + coord._width / 2, y: canevas.top + coord._y + coord._height / 2 };
    },
    [ligne, colonne] as const,
  );
  const boite = (await (await frame.frameElement()).boundingBox())!;
  return { x: boite.x + local.x, y: boite.y + local.y };
}

async function clicDroit(page: Page, frame: Frame, ligne: number, colonne: number) {
  const p = await point(page, frame, ligne, colonne);
  await page.mouse.click(p.x, p.y, { button: 'right' });
}

/** Libellés visibles du menu de cellule ouvert, dans l'ordre (« -- » pour un séparateur). */
const entreesMenu = (frame: Frame, menu: 'ssMenu' | 'viewModeMenu' = 'ssMenu') =>
  frame.evaluate((nom) => {
    const vue = (window as any).SSE.getController('DocumentHolder').getView('DocumentHolder');
    return vue[nom].items
      .filter((x: any) => x.cmpEl && !x.cmpEl.hasClass('hidden') && x.cmpEl.is(':visible'))
      .map((x: any) => (x.caption === '--' ? '--' : x.caption));
  }, menu);

const menuVisible = (frame: Frame, menu: 'ssMenu' | 'viewModeMenu' = 'ssMenu') =>
  frame.evaluate((nom) => {
    const vue = (window as any).SSE.getController('DocumentHolder').getView('DocumentHolder');
    return Boolean(vue[nom]?.isVisible?.());
  }, menu);

async function capturer(page: Page, nom: string) {
  if (CAPTURES) await page.screenshot({ path: `${CAPTURES}/${nom}.png` });
}

test.describe('Grolot : classeur seul', () => {
  test.describe.configure({ timeout: 240_000 });

  test('CLS-MOD : module de l’hôte dans la rangée du titre, sélecteur, action et menu « … »', async ({ page }) => {
    const frame = await ouvrir(page);
    await page.evaluate((module) => {
      const cadre = document.getElementById('editorFrame') as HTMLIFrameElement;
      cadre.contentWindow!.postMessage({ type: 'host:module', payload: module }, location.origin);
    }, MODULE);
    const module = frame.locator('#grolot-module');
    await expect(module).toBeVisible();
    // Ordre : sélecteurs, actions, « … », à droite de la rangée du titre.
    await expect(module.locator('button')).toHaveText(['Scénario A', 'Remplir les DPGF de l’acheteur', '']);
    await expect(module.locator('button.autres')).toHaveAttribute('aria-label', 'Autres actions du chiffrage');
    const rangee = await frame.evaluate(() => {
      const titre = document.getElementById('box-document-title')!.getBoundingClientRect();
      const boite = document.getElementById('grolot-module')!.getBoundingClientRect();
      return {
        dansTitre: boite.top >= titre.top && boite.bottom <= titre.bottom,
        droite: boite.left > titre.width / 2,
      };
    });
    expect(rangee).toEqual({ dansTitre: true, droite: true });

    // Sélecteur : la liste s'ouvre, l'élément courant en gras ; flèche bas puis Entrée choisit.
    await module.locator('button.selecteur').click();
    const liste = frame.locator('#grolot-module-menu-scenario');
    await expect(liste.locator('button')).toHaveText(['Scénario A', 'Scénario B']);
    await expect(liste.locator('button.courante')).toHaveText('Scénario A');
    expect(await liste.locator('button.courante').evaluate((b) => getComputedStyle(b).fontWeight)).toBe('700');
    await capturer(page, '01-module-scenario-ouvert');
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Enter');
    await expect(liste).toHaveCount(0);
    await expect
      .poll(() => recus(page, 'host:select'))
      .toEqual([{ type: 'host:select', payload: { id: 'scenario', value: 'b' } }]);

    // Action principale : bouton blanc au texte de la teinte de la barre ; le clic renvoie son id.
    const action = module.locator('button.action');
    expect(await action.evaluate((b) => getComputedStyle(b).backgroundColor)).toBe('rgb(255, 255, 255)');
    await action.click();
    await expect.poll(() => recus(page, 'host:action')).toEqual([{ type: 'host:action', payload: { id: 'remplir' } }]);

    // « … » : menu aligné à droite sous le bouton, séparateur et entrée désactivée compris ; Échap le ferme.
    await module.locator('button.autres').click();
    const autres = frame.locator('#grolot-module-menu');
    await expect(autres.locator('button')).toHaveText([
      'Exporter le DPGF de l’acheteur',
      'Exporter le DPGF Grolot (Excel)',
      'Verrouiller comme offre finale',
    ]);
    await expect(autres.locator('[role="separator"]')).toHaveCount(1);
    await expect(autres.locator('button').last()).toBeDisabled();
    const alignement = await frame.evaluate(() => {
      const bouton = document.querySelector('#grolot-module .autres')!.getBoundingClientRect();
      const menu = document.getElementById('grolot-module-menu')!.getBoundingClientRect();
      return { droite: Math.round(menu.right - bouton.right), dessous: menu.top >= bouton.bottom };
    });
    expect(alignement).toEqual({ droite: 0, dessous: true });
    await capturer(page, '02-module-autres-ouvert');
    // Cotes de la planche (BarreEditeur) : boutons de 20 px, « … » de 24 px, menus de 240 px au moins, entrées de 28 px.
    const cotes = await frame.evaluate(() => {
      const style = (selecteur: string) => {
        const el = document.querySelector(selecteur)!;
        const cs = getComputedStyle(el);
        const r = el.getBoundingClientRect();
        return { h: r.height, w: r.width, pad: cs.padding, font: `${cs.fontWeight} ${cs.fontSize}` };
      };
      const menu = getComputedStyle(document.getElementById('grolot-module-menu')!);
      const separateur = getComputedStyle(document.querySelector('#grolot-module-menu [role="separator"]')!);
      return {
        selecteur: style('#grolot-module .selecteur'),
        action: style('#grolot-module .action'),
        autres: style('#grolot-module .autres'),
        entree: style('#grolot-module-menu button'),
        menu: [menu.minWidth, menu.paddingTop, menu.borderTopColor, menu.borderTopLeftRadius, menu.boxShadow],
        separateur: [separateur.height, separateur.marginTop, separateur.backgroundColor],
      };
    });
    expect(cotes).toEqual({
      selecteur: { h: 20, w: expect.any(Number), pad: '0px 6px', font: '400 12px' },
      action: { h: 20, w: expect.any(Number), pad: '0px 10px', font: '700 12px' },
      autres: { h: 20, w: 24, pad: '0px', font: '400 12px' },
      entree: { h: 28, w: expect.any(Number), pad: '0px 16px', font: '400 12px' },
      menu: ['240px', '6px', 'rgb(208, 208, 208)', '2px', 'rgba(0, 0, 0, 0.15) 0px 2px 8px 0px'],
      separateur: ['1px', '4px', 'rgb(225, 225, 225)'],
    });
    await page.keyboard.press('Escape');
    await expect(autres).toHaveCount(0);
    await module.locator('button.autres').click();
    await autres.getByText('Exporter le DPGF Grolot (Excel)').click();
    await expect
      .poll(async () => (await recus(page, 'host:action')).map((m) => m.payload.id))
      .toEqual(['remplir', 'export-excel']);

    // Lecture seule : le module reste cliquable ; une action désactivée ou en cours ne part pas.
    await envoyer(page, 'document:set-readonly', { readonly: true });
    await action.click();
    await expect
      .poll(async () => (await recus(page, 'host:action')).map((m) => m.payload.id))
      .toEqual(['remplir', 'export-excel', 'remplir']);
    await page.evaluate((module) => {
      const cadre = document.getElementById('editorFrame') as HTMLIFrameElement;
      const occupe = { ...module, actions: [{ ...module.actions[0], busy: true }] };
      cadre.contentWindow!.postMessage({ type: 'host:module', payload: occupe }, location.origin);
    }, MODULE);
    await expect(action).toHaveAttribute('aria-busy', 'true');
    await expect(action).toBeDisabled();
    expect(await action.evaluate((b) => getComputedStyle(b).cursor)).toBe('progress');
    await envoyer(page, 'document:set-readonly', { readonly: false });
    // null retire tout.
    await page.evaluate(() => {
      const cadre = document.getElementById('editorFrame') as HTMLIFrameElement;
      cadre.contentWindow!.postMessage({ type: 'host:module', payload: null }, location.origin);
    });
    await expect(module).toBeHidden();
  });

  test('CLS-CTX : entrées de l’hôte en tête du clic droit, sous-menu, délai et onglet', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame, []);

    // Réponse de l'hôte : ses entrées en tête, puis un séparateur, puis le menu de l'éditeur.
    await page.evaluate((entrees) => ((window as any).__entrees = entrees), ENTREES_CELLULE);
    await viderRecus(page);
    await clicDroit(page, frame, 2, 1);
    await expect.poll(() => menuVisible(frame)).toBe(true);
    const demandes = await recus(page, 'sheet:context');
    expect(demandes).toHaveLength(1);
    expect(demandes[0].payload).toEqual({
      requestId: expect.any(String),
      feuille: 'metre',
      lignes: ['l3'],
      colonnes: ['c2'],
    });
    const entrees = await entreesMenu(frame);
    expect(entrees.slice(0, 5)).toEqual([
      'Ouvrir dans le repérage',
      'Ouvrir les pièces (3)',
      'Corriger les plans…',
      'Ajouter une note',
      '--',
    ]);
    expect(entrees.length).toBeGreaterThan(8);
    const ajouter = frame.locator('li', { hasText: 'Ajouter une note' }).filter({ visible: true }).first();
    await ajouter.hover();
    await expect(frame.getByText('Interface entre lots', { exact: true }).filter({ visible: true })).toBeVisible();
    await capturer(page, '03-clic-droit-entrees-hote');
    await frame.getByText('Interface entre lots', { exact: true }).filter({ visible: true }).click();
    await expect
      .poll(() => recus(page, 'host:action'))
      .toEqual([
        {
          type: 'host:action',
          payload: { id: 'note-interface', context: { feuille: 'metre', lignes: ['l3'], colonnes: ['c2'] } },
        },
      ]);
    await expect.poll(() => menuVisible(frame)).toBe(false);

    // Entrée simple : son id et le contexte ; une nouvelle ouverture ne garde pas les entrées précédentes.
    await viderRecus(page);
    await clicDroit(page, frame, 1, 0);
    await expect.poll(() => menuVisible(frame)).toBe(true);
    expect((await entreesMenu(frame)).filter((e: string) => e === 'Ouvrir dans le repérage')).toHaveLength(1);
    await frame.getByText('Ouvrir dans le repérage', { exact: true }).filter({ visible: true }).click();
    await expect
      .poll(async () => (await recus(page, 'host:action')).map((m) => m.payload))
      .toEqual([{ id: 'reperage', context: { feuille: 'metre', lignes: ['l2'], colonnes: ['c1'] } }]);

    // Liste vide : le menu de l'éditeur seul, sans attendre le délai.
    await page.evaluate(() => ((window as any).__entrees = []));
    await page.keyboard.press('Escape');
    let debut = Date.now();
    await clicDroit(page, frame, 3, 2);
    await expect.poll(() => menuVisible(frame), { intervals: [20] }).toBe(true);
    const vide = Date.now() - debut;
    expect((await entreesMenu(frame))[0]).not.toBe('Ouvrir dans le repérage');
    expect((await entreesMenu(frame))[0]).not.toBe('--');

    // Sans réponse : le menu de l'éditeur seul, au bout du délai (300 ms) et pas au-delà de façon perceptible.
    await page.evaluate(() => ((window as any).__entrees = null));
    await page.keyboard.press('Escape');
    await expect.poll(() => menuVisible(frame)).toBe(false);
    debut = Date.now();
    await clicDroit(page, frame, 3, 2);
    await expect.poll(() => menuVisible(frame), { intervals: [20] }).toBe(true);
    const sansReponse = Date.now() - debut;
    expect(sansReponse).toBeGreaterThanOrEqual(300);
    expect(sansReponse).toBeLessThan(1_200);
    expect(vide).toBeLessThan(sansReponse);
    expect((await entreesMenu(frame))[0]).not.toBe('Ouvrir dans le repérage');

    // Une plage : les identifiants de ses lignes et colonnes, null pour une ligne que Grolot ne connaît pas.
    await page.keyboard.press('Escape');
    await page.evaluate(() => ((window as any).__entrees = [{ id: 'plage', label: 'Ouvrir les pièces (3)' }]));
    await viderRecus(page);
    await frame.evaluate(() => {
      const api = (window as any).AscBuilder.Cell.Api;
      api.GetActiveSheet().GetRange('B2:C6').Select();
    });
    await clicDroit(page, frame, 2, 2);
    await expect.poll(() => menuVisible(frame)).toBe(true);
    expect((await recus(page, 'sheet:context'))[0].payload).toMatchObject({
      feuille: 'metre',
      lignes: ['l2', 'l3', 'l4'],
      colonnes: ['c2', 'c3'],
    });
    await page.keyboard.press('Escape');

    // Onglet de la feuille : même échange, les entrées en tête du menu de l'onglet.
    await page.evaluate(
      () => ((window as any).__entrees = [{ id: 'renommer-grolot', label: 'Ouvrir le plan du RDC' }]),
    );
    await viderRecus(page);
    const onglet = frame.locator('#status-sheets-bar li.active').first();
    await onglet.click({ button: 'right' });
    const menuOnglet = () =>
      frame.evaluate(() => {
        const barre = (window as any).SSE.getController('Statusbar').getView('Statusbar');
        return {
          visible: barre.tabMenu.isVisible(),
          entrees: barre.tabMenu.items
            .filter((x: any) => x.cmpEl && x.cmpEl.is(':visible'))
            .map((x: any) => (x.caption === '--' ? '--' : x.caption)),
        };
      });
    await expect.poll(async () => (await menuOnglet()).visible).toBe(true);
    expect((await recus(page, 'sheet:context'))[0].payload).toEqual({
      requestId: expect.any(String),
      feuille: 'metre',
      onglet: true,
    });
    const ouvert = (await menuOnglet()).entrees;
    expect(ouvert.slice(0, 2)).toEqual(['Ouvrir le plan du RDC', '--']);
    await capturer(page, '04-clic-droit-onglet');
    // Second clic droit sur l'onglet, menu ouvert : les entrées de l'éditeur gardent leur état, sans doublon.
    await onglet.click({ button: 'right' });
    await page.waitForTimeout(400);
    await expect.poll(async () => (await menuOnglet()).entrees).toEqual(ouvert);
    await frame.getByText('Ouvrir le plan du RDC', { exact: true }).filter({ visible: true }).click();
    await expect
      .poll(async () => (await recus(page, 'host:action')).map((m) => m.payload))
      .toEqual([{ id: 'renommer-grolot', context: { feuille: 'metre', onglet: true } }]);
    // Fermé, le menu de l'onglet retrouve ses entrées d'origine, à leur rang.
    expect((await menuOnglet()).visible).toBe(false);
    const premiere = await frame.evaluate(
      () => (window as any).SSE.getController('Statusbar').getView('Statusbar').tabMenu.items[0].value,
    );
    expect(premiere).toBe('ins');

    // Lecture seule : la sélection et le clic droit restent ; le menu de lecture porte les entrées de l'hôte.
    await envoyer(page, 'document:set-readonly', { readonly: true });
    await page.evaluate((entrees) => ((window as any).__entrees = entrees.slice(0, 2)), ENTREES_CELLULE);
    await clicDroit(page, frame, 2, 1);
    await expect.poll(() => menuVisible(frame, 'viewModeMenu')).toBe(true);
    expect((await entreesMenu(frame, 'viewModeMenu')).slice(0, 3)).toEqual([
      'Ouvrir dans le repérage',
      'Ouvrir les pièces (3)',
      '--',
    ]);
    await capturer(page, '05-clic-droit-lecture-seule');
    await page.keyboard.press('Escape');
  });

  for (const langue of ['fr-FR', 'en-US']) {
    test.describe(`listes de validation (${langue})`, () => {
      test.use({ locale: langue });

      test(`CLS-VAL : liste de Grolot posée avec sa flèche, valeurs intactes, renvoi des changements seulement (${langue})`, async ({
        page,
      }) => {
        const frame = await ouvrir(page);
        // L'éditeur lit les saisies dans la langue du poste : virgule décimale en français.
        const decimale = await frame.evaluate(
          () => (window as any).AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator,
        );
        expect(decimale).toBe(langue === 'fr-FR' ? ',' : '.');
        await lier(page, frame, [
          { l1: 'l2', c1: 'c3', l2: 'l4', c2: 'c3', valeurs: STATUTS },
          { l1: 'l2', c1: 'c4', l2: 'l4', c2: 'c4', valeurs: LOTS },
        ]);
        const lues = () =>
          frame.evaluate(() => {
            const w = window as any;
            const ws = w.Asc.editor.wbModel.getActiveWs();
            return (ws.dataValidations?.elems ?? []).map((dv: any) => ({
              plages: dv.ranges.map((r: any) => [r.r1, r.c1, r.r2, r.c2]),
              valeurs: dv._getListValues(ws)[0],
              liste: dv.type === w.Asc.EDataValidationType.List,
              fleche: !dv.showDropDown,
              erreur: dv.showErrorMessage,
            }));
          });
        expect(await lues()).toEqual([
          { plages: [[1, 2, 3, 2]], valeurs: STATUTS, liste: true, fleche: true, erreur: false },
          { plages: [[1, 3, 3, 3]], valeurs: LOTS, liste: true, fleche: true, erreur: false },
        ]);

        // Flèche de la cellule Statut, puis la liste ouverte comme au clic sur la flèche (Alt+Bas).
        const p = await point(page, frame, 2, 2);
        await page.mouse.click(p.x, p.y);
        await page.waitForTimeout(300);
        await capturer(page, `06-fleche-statut-${langue}`);
        await page.keyboard.press('Alt+ArrowDown');
        const choix = frame.getByText('Validé, relu', { exact: true }).filter({ visible: true });
        await expect(choix).toBeVisible();
        for (const valeur of STATUTS)
          await expect(frame.getByText(valeur, { exact: true }).filter({ visible: true })).toBeVisible();
        await capturer(page, `07-liste-statut-${langue}`);
        await viderRecus(page);
        await choix.click();
        await envoyer(page, 'sheet:flush');
        const ecrites = (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
        expect(ecrites).toContainEqual({
          op: 'cellules.ecrire',
          feuille: 'metre',
          cellules: [{ l: 'l3', c: 'c3', t: 's', v: 'Validé, relu' }],
        });
        expect(ecrites.some((op: any) => 'validations' in op)).toBe(false);

        // Source tapée dans la fenêtre « Validation des données », avec le séparateur de liste de la langue.
        const separateur = langue === 'fr-FR' ? ';' : ',';
        // La même liste reposée par l'utilisateur sur une partie de la plage : même sens, rien ne part.
        const poser = (plage: string, source: string) =>
          frame.evaluate(
            ([adresse, formule]) => {
              const w = window as any;
              w.AscBuilder.Cell.Api.GetActiveSheet().GetRange(adresse).Select();
              // Comme la fenêtre « Validation des données » : les réglages de la sélection, ou une validation neuve.
              let props = w.Asc.editor.asc_getDataValidationProps();
              if (typeof props !== 'object') props = w.Asc.editor.asc_getDataValidationProps(null);
              props.asc_setType(w.Asc.EDataValidationType.List);
              props.asc_setFormula1(new w.Asc.CDataFormula(formule));
              w.Asc.editor.asc_setDataValidation(props);
            },
            [plage, source] as const,
          );
        await viderRecus(page);
        await poser('D3:D4', LOTS.join(separateur));
        await envoyer(page, 'sheet:flush');
        const memes = (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
        expect(memes.some((op: any) => 'validations' in op)).toBe(false);

        // Une liste ajoutée par l'utilisateur part vers Grolot, en identifiants.
        await viderRecus(page);
        await poser('B2:B4', ['Murs', 'Plafonds'].join(separateur));
        await envoyer(page, 'sheet:flush');
        const modif = (await recus(page, 'sheet:changes'))
          .flatMap((m) => m.payload.operations)
          .find((op: any) => op.op === 'feuille.modifier' && 'validations' in op);
        expect(modif?.validations).toEqual(
          expect.arrayContaining([
            { l1: 'l2', c1: 'c2', l2: 'l4', c2: 'c2', valeurs: ['Murs', 'Plafonds'] },
            { l1: 'l2', c1: 'c3', l2: 'l4', c2: 'c3', valeurs: STATUTS },
            { l1: 'l2', c1: 'c4', l2: 'l4', c2: 'c4', valeurs: LOTS },
          ]),
        );
        expect(modif?.validations).toHaveLength(3);

        // Une opération de Grolot remplace les listes ; l'éditeur ne la renvoie pas.
        await viderRecus(page);
        await envoyer(page, 'sheet:apply', {
          operations: [
            {
              op: 'feuille.modifier',
              feuille: 'metre',
              validations: [{ l1: 'l2', c1: 'c3', l2: 'l4', c2: 'c3', valeurs: ['Oui', 'Non, pas encore'] }],
            },
          ],
        });
        expect(await lues()).toEqual([
          { plages: [[1, 2, 3, 2]], valeurs: ['Oui', 'Non, pas encore'], liste: true, fleche: true, erreur: false },
        ]);
        await envoyer(page, 'sheet:flush');
        expect(
          (await recus(page, 'sheet:changes'))
            .flatMap((m) => m.payload.operations)
            .some((op: any) => 'validations' in op),
        ).toBe(false);
      });
    });
  }
});
