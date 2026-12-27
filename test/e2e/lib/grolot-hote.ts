import type { Frame, Page } from '@playwright/test';
import { buildXlsx, toBase64 } from './ooxml';
import { expect } from './l0';

/**
 * Page de démo d'intégration jouant la page hôte de Grolot : messages envoyés au tableur et reçus de lui, classeur
 * lié de quatre lignes et quatre colonnes (identifiants l1…l4, c1…c4), cases à l'écran et captures (dans
 * GROLOT_CAPTURES quand la variable est posée).
 */
const CAPTURES = process.env.GROLOT_CAPTURES;

export const VALEURS = [
  ['N°', 'Désignation', 'Statut', 'Lot'],
  ['1', 'Peinture des murs', 'Non commencé', 'Lot 1 – Peinture'],
  ['2', 'Plafonds', 'En cours', 'Lot 1 – Peinture'],
  ['3', 'Boiseries', 'À vérifier', 'Lot 2 – Sols'],
];
const XLSX_B64 = toBase64(buildXlsx({ rows: VALEURS }));

export type Recu = { id?: string; type: string; payload: any };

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

export const envoyer = (page: Page, type: string, payload: unknown = {}) =>
  page.evaluate(([t, p]) => (window as any).__envoyer(t, p), [type, payload] as const);
export const recus = (page: Page, type: string): Promise<Recu[]> =>
  page.evaluate(
    (t) =>
      (window as any).__recus
        .filter((m: Recu) => m.type === t)
        .map((m: Recu) => ({ type: m.type, payload: m.payload })),
    type,
  );
export const viderRecus = (page: Page) => page.evaluate(() => ((window as any).__recus = []));

export function editeur(page: Page): Frame {
  const frame = page.frames().find((f) => f.name() === 'frameEditor');
  if (!frame) throw new Error('Éditeur introuvable');
  return frame;
}

/** Fichier vide dont part un classeur sans cadre de l'acheteur. */
export const FICHIER_VIDE = { fileName: 'Classeur.csv', b64: btoa('\n') };

export async function ouvrir(
  page: Page,
  fichier: { fileName: string; b64: string } = { fileName: 'Classeur.xlsx', b64: XLSX_B64 },
): Promise<Frame> {
  await page.goto('/embed-demo.html');
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  await hote(page);
  await page.evaluate(async ({ fileName, b64 }) => {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    await post('document:open-buffer', { fileName, buffer: bytes.buffer, readonly: false });
  }, fichier);
  await expect
    .poll(() => page.evaluate(() => Boolean(window.__ooFrames.readyEditor())), { timeout: 60_000 })
    .toBe(true);
  await page.waitForTimeout(800);
  return editeur(page);
}

/**
 * Classeur lié : la feuille du fichier devient la feuille Métré de Grolot, ses lignes l1…l4, ses colonnes c1…c4.
 * `notes` pose des notes de case (`n`) par clé « ligne:colonne » d'identifiants.
 */
export async function lier(
  page: Page,
  frame: Frame,
  options: { validations?: unknown[]; notes?: Record<string, string> } = {},
): Promise<string> {
  const nom = await frame.evaluate(() => (window as any).Asc.editor.wbModel.getActiveWs().getName());
  const lignes = [0, 1, 2, 3].map((p) => ({ id: `l${p + 1}`, p, ps: p, h: null, m: false }));
  const colonnes = [0, 1, 2, 3].map((p) => ({ id: `c${p + 1}`, p, ps: p, w: null, m: false }));
  const cellules = VALEURS.flatMap((ligne, r) =>
    ligne.map((v, c) => {
      const n = options.notes?.[`l${r + 1}:c${c + 1}`];
      return { l: `l${r + 1}`, c: `c${c + 1}`, t: /^\d+$/.test(v) ? 'n' : 's', v, ...(n ? { n } : {}) };
    }),
  );
  const feuille = { id: 'metre', nom, position: 0, masquee: false, role: 'metre', lignes, colonnes, cellules };
  const instantane = { id: 'classeur', version: 1, feuilles: [{ ...feuille, validations: options.validations ?? [] }] };
  await envoyer(page, 'sheet:bind', { instantane });
  await page.waitForTimeout(500);
  return nom;
}

/** Point d'une cellule à l'écran, calculé par l'éditeur. */
export async function point(page: Page, frame: Frame, ligne: number, colonne: number) {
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

export async function clicDroit(page: Page, frame: Frame, ligne: number, colonne: number) {
  const p = await point(page, frame, ligne, colonne);
  await page.mouse.click(p.x, p.y, { button: 'right' });
}

export async function capturer(page: Page, nom: string) {
  if (CAPTURES) await page.screenshot({ path: `${CAPTURES}/${nom}.png` });
}

export type Feuille = { id: string; nom: string; lignes: any[]; colonnes: any[]; cellules: any[] } & Record<
  string,
  any
>;

/** Feuille créée dans Grolot, absente de tout fichier ; lignes `<id>l1`…, colonnes `<id>c1`…, `cases` par place. */
export const feuilleNeuve = (
  nom: string,
  id: string,
  position: number,
  cases: Record<string, Record<string, unknown>> = {},
  { lignes = 9, colonnes = 4 } = {},
): Feuille => ({
  id,
  nom,
  position,
  masquee: false,
  role: 'libre',
  lignes: Array.from({ length: lignes }, (_, p) => ({ id: `${id}l${p + 1}`, p, ps: null, h: null, m: false })),
  colonnes: Array.from({ length: colonnes }, (_, p) => ({ id: `${id}c${p + 1}`, p, ps: null, w: null, m: false })),
  cellules: Object.entries(cases).map(([place, contenu]) => {
    const [l, c] = place.split(':');
    return { l: `${id}l${l}`, c: `${id}c${c}`, t: 's', v: '', ...contenu };
  }),
});

export const reponse = async (page: Page, type: string, payload: unknown = {}) =>
  (await envoyer(page, type, payload)) as { type: string; payload: any };

/** Feuilles du fichier ouvert, telles que Grolot les enregistrerait ; `neuves` : absentes du fichier à rouvrir. */
export async function enregistrer(page: Page, neuves = false): Promise<Feuille[]> {
  const places = (liste: any[]) => liste.map((item, p) => ({ ...item, p, ps: neuves ? null : p }));
  const feuilles = (await reponse(page, 'sheet:snapshot')).payload.feuilles as Feuille[];
  return feuilles.map((lue, position) => ({
    ...lue,
    position,
    lignes: places(lue.lignes),
    colonnes: places(lue.colonnes),
  }));
}

export const lierA = (page: Page, feuilles: Feuille[]) =>
  reponse(page, 'sheet:bind', { instantane: { id: 'classeur', version: 1, feuilles } });

/** Ouvre le fichier et le lie à ses feuilles telles que Grolot les a lues, puis changées par `enregistrees`. */
export async function ouvrirLie(
  page: Page,
  fichier: Uint8Array,
  enregistrees: (feuille: Feuille) => Feuille = (feuille) => feuille,
) {
  const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64: toBase64(fichier) });
  const feuilles = (await enregistrer(page)).map(enregistrees);
  expect((await lierA(page, feuilles)).type).toBe('sheet:bound');
  await envoyer(page, 'sheet:flush');
  await viderRecus(page);
  return { frame, feuille: feuilles[0], feuilles };
}

/** Réponse du tableur à des opérations de Grolot. */
export const appliquer = async (page: Page, operations: unknown[], origine?: 'ailleurs' | 'remise') =>
  (await reponse(page, 'sheet:apply', { operations, origine })).type;

/** Opérations que l'écran envoie à Grolot, les dernières comprises. */
export async function envoyees(page: Page): Promise<any[]> {
  await envoyer(page, 'sheet:flush');
  return (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
}

/** Les mêmes, sans les résultats que l'éditeur a recalculés de lui-même. */
export const saisies = async (page: Page): Promise<any[]> =>
  (await envoyees(page)).filter(({ op }) => op !== 'cellules.resultats');

/** Valeurs calculées d'une plage (« B1:C3 ») ; `formules`, leur formule anglaise. */
export const lire = (frame: Frame, plage: string, nom?: string, formules = false): Promise<string[][]> =>
  frame.evaluate(
    ([adresse, feuille, enFormules]) => {
      const wb = (window as any).Asc.editor.wbModel;
      const ws = feuille ? wb.getWorksheetByName(feuille) : wb.getActiveWs();
      const { r1, r2, c1, c2 } = ws.getRange2(adresse).bbox;
      const suite = (de: number, a: number) => Array.from({ length: a - de + 1 }, (_, i) => de + i);
      const cellule = (r: number, c: number) => ws.getCell3(r, c);
      return suite(r1, r2).map((r) =>
        suite(c1, c2).map((c) => (enFormules ? cellule(r, c).getFormula() : cellule(r, c).getValueWithoutFormat())),
      );
    },
    [plage, nom, formules] as const,
  );

/** Saisie au clavier dans une case ; `matricielle` la valide par Ctrl+Maj+Entrée. */
export async function saisir(
  page: Page,
  frame: Frame,
  [ligne, colonne]: [number, number],
  texte: string,
  matricielle = false,
) {
  const p = await point(page, frame, ligne, colonne);
  await page.mouse.click(p.x, p.y);
  await page.keyboard.type(texte);
  await page.keyboard.press(matricielle ? 'Control+Shift+Enter' : 'Enter');
  await page.waitForTimeout(900);
}
