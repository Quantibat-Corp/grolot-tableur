import type { Frame, Page } from '@playwright/test';
import { capturer, editeur, envoyer, FICHIER_VIDE, lier, ouvrir, point, recus, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/**
 * Fils de commentaires de Grolot (host:comments) dans l'éditeur réel : posés sur leur case, réponse et résolution
 * renvoyées à l'hôte, texte de Grolot remis, fil retiré, notes de case (`n`) laissées telles quelles. Les gestes
 * passent par le contrôleur des commentaires de l'éditeur, comme les boutons de sa fenêtre de commentaires.
 */
const FIL_A = {
  id: 'fil-a',
  feuille: 'metre',
  ligne: 'l2',
  colonne: 'c2',
  auteur: 'Maxime Durand',
  date: '2026-12-18T09:30:00Z',
  texte: 'Vérifier la hauteur sous plafond, l’étage « 2 »',
  resolu: false,
  reponses: [{ id: 'rep-1', auteur: 'Claire Petit', date: '2026-12-18T10:05:00Z', texte: 'Relevé fait : 2,70 m' }],
};
const FIL_B = {
  id: 'fil-b',
  feuille: 'metre',
  ligne: 'l3',
  colonne: 'c3',
  auteur: 'Claire Petit',
  date: '2026-12-17T16:00:00Z',
  texte: 'Statut à confirmer avec l’entreprise',
  resolu: true,
  reponses: [],
};
const NOTE = 'Note du métreur, à garder';

const poster = (page: Page, type: string, payload: unknown) =>
  page.evaluate(
    ([t, p]) => {
      const cadre = document.getElementById('editorFrame') as HTMLIFrameElement;
      cadre.contentWindow!.postMessage({ type: t, payload: p }, location.origin);
    },
    [type, payload] as const,
  );

/** Commentaires de la feuille, dans l'ordre de leurs cases. */
const commentaires = (frame: Frame) =>
  frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    return ws.aComments
      .map((c: any) => ({
        id: c.asc_getId(),
        case: `${c.nRow}:${c.nCol}`,
        marque: c.asc_getUserData(),
        auteur: c.asc_getUserName(),
        date: c.asc_getOnlyOfficeTime(),
        texte: c.asc_getText(),
        resolu: c.asc_getSolved(),
        reponses: c.aReplies.map((r: any) => [r.asc_getUserData(), r.asc_getUserName(), r.asc_getText()]),
      }))
      .sort((a: any, b: any) => a.case.localeCompare(b.case));
  });

/** Geste de la fenêtre de commentaires de l'éditeur sur le commentaire `id`. */
const geste = (frame: Frame, nom: string, ...args: unknown[]) =>
  frame.evaluate(
    ([n, a]) => {
      const controleur = (window as any).SSE.getController('Common.Controllers.Comments');
      return controleur[n as string](...(a as unknown[]));
    },
    [nom, args] as const,
  );

const historique = (frame: Frame) =>
  frame.evaluate(() => {
    const h = (window as any).AscCommon.History;
    return [h.Index, h.Points.length];
  });

const operations = async (page: Page) => {
  await envoyer(page, 'sheet:flush');
  return (await recus(page, 'sheet:changes')).flatMap((m) => m.payload.operations);
};

for (const langue of ['fr-FR', 'en-US']) {
  test.describe(`Grolot : fils de commentaires (${langue})`, () => {
    test.use({ locale: langue });
    test.describe.configure({ timeout: 240_000 });

    test(`CLS-COM : fils posés, réponse et résolution renvoyées, texte remis, fil retiré (${langue})`, async ({
      page,
    }) => {
      const frame = await ouvrir(page);
      await lier(page, frame, { notes: { 'l4:c2': NOTE } });
      await viderRecus(page);
      const avant = await historique(frame);

      await poster(page, 'host:comments', { fils: [FIL_A, FIL_B] });
      await expect.poll(async () => (await commentaires(frame)).length).toBe(3);
      const poses = await commentaires(frame);
      expect(poses.map(({ id: _id, ...c }: any) => c)).toEqual([
        {
          case: '1:1',
          marque: 'grolot:fil:fil-a',
          auteur: 'Maxime Durand',
          date: String(Date.parse(FIL_A.date)),
          texte: FIL_A.texte,
          resolu: false,
          reponses: [['grolot:reponse:rep-1', 'Claire Petit', 'Relevé fait : 2,70 m']],
        },
        {
          case: '2:2',
          marque: 'grolot:fil:fil-b',
          auteur: 'Claire Petit',
          date: String(Date.parse(FIL_B.date)),
          texte: FIL_B.texte,
          resolu: true,
          reponses: [],
        },
        expect.objectContaining({ case: '3:1', marque: '', texte: NOTE }),
      ]);
      // Ni annulable, ni changement du classeur : rien dans l'historique, rien envoyé à Grolot.
      expect(await historique(frame)).toEqual(avant);
      expect(await operations(page)).toEqual([]);

      // Le même ensemble réappliqué ne touche à rien.
      await poster(page, 'host:comments', { fils: [FIL_A, FIL_B] });
      await page.waitForTimeout(300);
      expect(await commentaires(frame)).toEqual(poses);

      // Fenêtre des commentaires ouverte sur le fil, comme au clic sur la case.
      const idA = poses[0].id;
      await frame.evaluate((id) => (window as any).Asc.editor.asc_showComment(id, false), idA);
      await page.waitForTimeout(400);
      await capturer(page, `08-fil-commentaire-${langue}`);

      // Réponse écrite dans le tableur : envoyée à Grolot et montrée tout de suite.
      await viderRecus(page);
      await geste(frame, 'onAddReplyComment', idA, 'Je repasse demain, d’accord');
      await expect
        .poll(() => recus(page, 'sheet:comment-reply'))
        .toEqual([{ type: 'sheet:comment-reply', payload: { fil: 'fil-a', texte: 'Je repasse demain, d’accord' } }]);
      await expect
        .poll(async () => (await commentaires(frame))[0].reponses.map((r: string[]) => r[2]))
        .toEqual(['Relevé fait : 2,70 m', 'Je repasse demain, d’accord']);

      // Résolution : envoyée, montrée, et la réponse déjà envoyée ne repart pas.
      await geste(frame, 'onResolveComment', (await commentaires(frame))[0].id);
      await expect
        .poll(() => recus(page, 'sheet:comment-resolve'))
        .toEqual([{ type: 'sheet:comment-resolve', payload: { fil: 'fil-a', resolu: true } }]);
      await expect.poll(async () => (await commentaires(frame))[0].resolu).toBe(true);
      expect(await recus(page, 'sheet:comment-reply')).toHaveLength(1);

      // Texte de Grolot modifié, réponse de Grolot supprimée, fil supprimé : remis tels que servis, sans envoi.
      await viderRecus(page);
      await geste(frame, 'onChangeComment', (await commentaires(frame))[0].id, 'Texte changé');
      await expect.poll(async () => (await commentaires(frame))[0].texte).toBe(FIL_A.texte);
      const uiReponse = await frame.evaluate(
        (id) => {
          const controleur = (window as any).SSE.getController('Common.Controllers.Comments');
          return controleur.findComment(id).get('replys')[0].get('id');
        },
        (await commentaires(frame))[0].id,
      );
      await geste(frame, 'onRemoveReplyComment', (await commentaires(frame))[0].id, uiReponse);
      await page.waitForTimeout(300);
      expect((await commentaires(frame))[0].reponses.map((r: string[]) => r[2])).toEqual([
        'Relevé fait : 2,70 m',
        'Je repasse demain, d’accord',
      ]);
      await geste(frame, 'onRemoveComment', (await commentaires(frame))[0].id);
      await page.waitForTimeout(300);
      expect((await commentaires(frame)).map((c: any) => c.marque)).toEqual([
        'grolot:fil:fil-a',
        'grolot:fil:fil-b',
        '',
      ]);
      // La fenêtre des commentaires montre le fil remis.
      const fenetre = await frame.evaluate(() => {
        const controleur = (window as any).SSE.getController('Common.Controllers.Comments');
        return controleur.collection
          .filter((c: any) => c.get('userdata') === 'grolot:fil:fil-a')
          .map((c: any) => [c.get('comment'), c.get('username'), c.get('replys').length]);
      });
      expect(fenetre).toEqual([[FIL_A.texte, 'Maxime Durand', 2]]);
      expect(await recus(page, 'sheet:comment-reply')).toEqual([]);
      expect(await recus(page, 'sheet:comment-resolve')).toEqual([]);

      // Le host:comments suivant fait foi : Grolot n'a pas pris la réponse, le fil revient tel que servi.
      await poster(page, 'host:comments', { fils: [FIL_A, FIL_B] });
      await expect
        .poll(async () => {
          const [a] = await commentaires(frame);
          return [a.resolu, a.reponses.length];
        })
        .toEqual([false, 1]);

      // Fil retiré, puis tous : la note de case reste.
      await poster(page, 'host:comments', { fils: [FIL_B] });
      await expect
        .poll(async () => (await commentaires(frame)).map((c: any) => c.marque))
        .toEqual(['grolot:fil:fil-b', '']);
      await poster(page, 'host:comments', { fils: [] });
      await expect.poll(async () => (await commentaires(frame)).map((c: any) => c.texte)).toEqual([NOTE]);

      // Rien de tout cela n'est parti comme une note ou un changement de la feuille.
      expect(await operations(page)).toEqual([]);
    });

    test(`CLS-COM-2 : note de case prioritaire, ligne insérée, lecture seule, fichier enregistré (${langue})`, async ({
      page,
    }) => {
      const frame = await ouvrir(page);
      await lier(page, frame, { notes: { 'l4:c2': NOTE } });
      const cases = async (f: Frame = frame) => (await commentaires(f)).map((c: any) => [c.case, c.marque || c.texte]);

      // Un fil sur la case d'une note n'est pas montré : la case ne porte qu'un commentaire, la note reste.
      await poster(page, 'host:comments', { fils: [FIL_A, { ...FIL_B, id: 'fil-c', ligne: 'l4', colonne: 'c2' }] });
      await expect
        .poll(() => cases())
        .toEqual([
          ['1:1', 'grolot:fil:fil-a'],
          ['3:1', NOTE],
        ]);

      // Ligne insérée au-dessus par l'utilisateur : fil et note suivent leur case, seule l'insertion part.
      await viderRecus(page);
      await frame.evaluate(() => {
        const w = window as any;
        w.AscBuilder.Cell.Api.GetActiveSheet().GetRange('A1').Select();
        w.Asc.editor.asc_insertCells(w.Asc.c_oAscInsertOptions.InsertRows);
      });
      expect((await operations(page)).map((op: any) => op.op)).toEqual(['lignes.inserer']);
      await poster(page, 'host:comments', { fils: [FIL_A] });
      await page.waitForTimeout(300);
      expect(await cases()).toEqual([
        ['2:1', 'grolot:fil:fil-a'],
        ['4:1', NOTE],
      ]);

      // Lecture seule : le fil se lit, l'éditeur ne propose ni réponse ni résolution.
      await envoyer(page, 'document:set-readonly', { readonly: true });
      await page.waitForTimeout(300);
      expect(
        await frame.evaluate(() => (window as any).SSE.getController('Common.Controllers.Comments').mode.canComments),
      ).toBe(false);
      const id = (await commentaires(frame)).find((c: any) => c.marque === 'grolot:fil:fil-a').id;
      await frame.evaluate((i) => (window as any).Asc.editor.asc_showComment(i, false), id);
      await page.waitForTimeout(400);
      await capturer(page, `09-fil-lecture-seule-${langue}`);
      await envoyer(page, 'document:set-readonly', { readonly: false });

      // Fichier enregistré : sans les fils de Grolot, qui restent dans l'éditeur ; rouvert, la note seule revient.
      const fichier = await page.evaluate(async () => {
        const r: any = await post('document:save', {});
        const f = r.payload?.file ?? r.file;
        const octets = new Uint8Array(await f.arrayBuffer());
        let bin = '';
        for (const b of octets) bin += String.fromCharCode(b);
        return btoa(bin);
      });
      expect(await cases()).toEqual([
        ['2:1', 'grolot:fil:fil-a'],
        ['4:1', NOTE],
      ]);
      await page.evaluate(async (b64) => {
        const bin = atob(b64);
        const octets = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) octets[i] = bin.charCodeAt(i);
        await post('document:open-buffer', { fileName: 'Classeur.xlsx', buffer: octets.buffer, readonly: false });
      }, fichier);
      await expect
        .poll(() => page.evaluate(() => Boolean(window.__ooFrames.readyEditor())), { timeout: 60_000 })
        .toBe(true);
      await page.waitForTimeout(1000);
      expect(await cases(editeur(page))).toEqual([['4:1', NOTE]]);
    });
  });
}

test('CLS-NOTE : la note d’une feuille ajoutée par Grolot s’ouvre au survol et dans le panneau', async ({ page }) => {
  test.setTimeout(120_000);
  const frame = await ouvrir(page, FICHIER_VIDE);
  // Le classeur Métré et Chiffrage part d'un fichier vide : ses feuilles sont toutes ajoutées après l'ouverture.
  const chiffrage = {
    id: 'chiffrage',
    nom: 'Chiffrage',
    position: 0,
    masquee: false,
    role: 'chiffrage',
    lignes: [0, 1, 2].map((p) => ({ id: `l${p}`, p, ps: p, h: null, m: false })),
    colonnes: [0, 1, 2].map((p) => ({ id: `c${p}`, p, ps: p, w: null, m: false })),
    cellules: [{ l: 'l2', c: 'c1', t: 'n', v: '9.5', n: NOTE }],
  };
  await envoyer(page, 'sheet:bind', { instantane: { id: 'classeur', version: 1, feuilles: [chiffrage] } });
  await page.waitForTimeout(1500);

  const panneau = await frame.evaluate(() =>
    (window as any).SSE.getController('Common.Controllers.Comments').collection.map((c: any) => [
      c.get('username'),
      c.get('comment'),
    ]),
  );
  expect(panneau).toEqual([['Note', NOTE]]);

  const { x, y } = await point(page, frame, 2, 1);
  await page.mouse.move(x + 150, y + 90);
  await page.mouse.move(x, y, { steps: 12 });
  await expect(frame.getByText(NOTE).first()).toBeVisible();
  await capturer(page, '10-note-au-survol');
});
