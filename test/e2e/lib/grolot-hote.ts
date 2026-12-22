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
