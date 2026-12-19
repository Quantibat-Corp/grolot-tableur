import { afterEach, describe, expect, it, vi } from 'vitest';
import { lireNotes } from '../../lib/grolot/annotations';
import { filDe, gestes, lireFils, memeVue, vueLue, vueVoulue, type Fil } from '../../lib/grolot/commentaires';
import { FilsCommentaires, type CaseEditeur } from '../../lib/grolot/fils-commentaires';

const FIL: Fil = {
  id: 'fil-a',
  feuille: 'metre',
  ligne: 'l2',
  colonne: 'c2',
  auteur: 'Maxime Durand',
  date: '2026-12-18T09:30:00Z',
  texte: 'Vérifier la hauteur, l’étage « 2 »',
  resolu: false,
  reponses: [{ id: 'rep-1', auteur: 'Claire Petit', date: '2026-12-18T10:05:00Z', texte: 'Relevé fait : 2,70 m' }],
};

/** Commentaire de l'éditeur factice, avec les accesseurs de asc_CCommentData. */
class Commentaire {
  sText = '';
  sUserName = '';
  sUserId = '';
  sOOTime = '';
  sTime = '';
  bSolved = false;
  bDocument = true;
  m_sUserData = '';
  aReplies: Commentaire[] = [];
  nRow = 0;
  nCol = 0;
  nId = '';
  oParent: Commentaire | null = null;
  asc_putText(v: string) {
    this.sText = v;
  }
  asc_getText() {
    return this.sText;
  }
  asc_putUserName(v: string) {
    this.sUserName = v;
  }
  asc_getUserName() {
    return this.sUserName;
  }
  asc_putUserId(v: string) {
    this.sUserId = v;
  }
  asc_putOnlyOfficeTime(v: string) {
    this.sOOTime = v;
  }
  asc_getOnlyOfficeTime() {
    return this.sOOTime;
  }
  asc_putTime(v: string) {
    this.sTime = v;
  }
  asc_putSolved(v: boolean) {
    this.bSolved = v;
  }
  asc_getSolved() {
    return this.bSolved;
  }
  asc_putUserData(v: string) {
    this.m_sUserData = v;
  }
  asc_getUserData() {
    return this.m_sUserData;
  }
  asc_putDocumentFlag(v: boolean) {
    this.bDocument = v;
  }
  asc_putCol(v: number) {
    this.nCol = v;
  }
  asc_putRow(v: number) {
    this.nRow = v;
  }
  asc_getId() {
    return this.nId;
  }
  asc_addReply(r: Commentaire) {
    r.oParent = this;
    this.aReplies.push(r);
  }
}

const note = (ligne: number, colonne: number, texte: string) =>
  Object.assign(new Commentaire(), {
    nRow: ligne,
    nCol: colonne,
    sText: texte,
    bDocument: false,
    nId: `note-${ligne}`,
  });

/** Éditeur factice : une feuille, son commentateur et les rappels de l'API. */
function editeur() {
  let suivant = 0;
  const rappels: Record<string, (...args: any[]) => void> = {};
  const journal: string[] = [];
  const ws: any = { aComments: [] as Commentaire[], getId: () => 'ws1', getIndex: () => 0 };
  const commentateur = {
    addComment(c: Commentaire) {
      c.nId = `c${++suivant}`;
      ws.aComments.push(c);
      journal.push(`ajout ${c.nRow}:${c.nCol}`);
    },
    changeComment(id: string, data: Commentaire) {
      const c = ws.aComments.find((x: Commentaire) => x.nId === id);
      Object.assign(c, {
        sText: data.sText,
        bSolved: data.bSolved,
        aReplies: data.aReplies,
        m_sUserData: data.m_sUserData,
      });
      journal.push(`change ${id}`);
      rappels.asc_onChangeCommentData?.(id, c);
    },
    removeComment(id: string) {
      ws.aComments = ws.aComments.filter((x: Commentaire) => x.nId !== id);
      journal.push(`retrait ${id}`);
      rappels.asc_onRemoveComment?.(id);
    },
  };
  const historique = { coupe: 0, TurnOff: vi.fn(() => historique.coupe++), TurnOn: vi.fn(() => historique.coupe--) };
  const telecharger = vi.fn((_options?: unknown) => ws.aComments.map((c: Commentaire) => c.sText));
  const win = {
    AscCommon: { History: historique },
    Asc: {
      asc_CCommentData: Commentaire,
      editor: {
        wbModel: { aWorksheets: [ws], getWorksheetById: (id: string) => (id === 'ws1' ? ws : null) },
        wb: { getWorksheet: () => ({ cellCommentator: commentateur }) },
        asc_registerCallback: (nom: string, f: (...args: any[]) => void) => (rappels[nom] = f),
        asc_DownloadAs: telecharger,
      },
    },
  };
  return { win, ws, journal, rappels, historique, telecharger };
}

function installe(
  cases: Record<string, CaseEditeur | null | undefined> = { 'l2:c2': { wsId: 'ws1', ligne: 1, colonne: 1 } },
) {
  vi.useFakeTimers();
  const e = editeur();
  const envoyer = vi.fn();
  const localisation = {
    localiser: vi.fn((_f: string, l: string, c: string) => (`${l}:${c}` in cases ? cases[`${l}:${c}`] : null)),
  };
  const fils = new FilsCommentaires(localisation, () => e.win, envoyer);
  fils.installer(e.win);
  return { ...e, envoyer, fils, localisation };
}

afterEach(() => {
  vi.useRealTimers();
});

describe('fils reçus de Grolot', () => {
  it('garde les fils bien formés, une fois chacun, avec leurs réponses', () => {
    expect(
      lireFils({
        fils: [
          FIL,
          { ...FIL, texte: 'doublon' },
          { id: 'x', feuille: 'metre', ligne: 'l1' },
          { ...FIL, id: 'fil-b', resolu: 'oui', reponses: [{ id: 'r', texte: 'ok' }, { texte: 'sans id' }] },
        ],
      }),
    ).toEqual([
      FIL,
      { ...FIL, id: 'fil-b', resolu: false, reponses: [{ id: 'r', auteur: '', date: '', texte: 'ok' }] },
    ]);
    expect(lireFils(null)).toEqual([]);
  });

  it('marque : un fil de Grolot se reconnaît, une note non', () => {
    expect(filDe({ asc_getUserData: () => 'grolot:fil:fil-a' })).toBe('fil-a');
    expect(filDe({ asc_getUserData: () => '' })).toBeNull();
    expect(filDe({ asc_getUserData: () => 'grolot:fil:' })).toBeNull();
  });

  it('les notes de case ne lisent pas les fils', () => {
    const fil = Object.assign(note(1, 1, 'Fil'), { m_sUserData: 'grolot:fil:fil-a' });
    expect([...lireNotes({ aComments: [fil, note(3, 1, 'Note du métreur')] })]).toEqual([['3:1', 'Note du métreur']]);
  });
});

describe('comparaison par le sens', () => {
  it('le commentaire posé se relit comme voulu ; une réponse en plus ou un texte changé diffèrent', () => {
    const { fils, ws } = installe();
    fils.definir({ fils: [FIL] });
    const [pose] = ws.aComments;
    expect(memeVue(vueLue(pose), vueVoulue(FIL))).toBe(true);
    expect(memeVue(vueLue(pose), vueVoulue({ ...FIL, texte: 'Autre' }))).toBe(false);
    expect(
      memeVue(vueLue(pose), vueVoulue(FIL, { resolu: false, envoyees: [{ auteur: 'Moi', date: null, texte: 'ok' }] })),
    ).toBe(false);
  });

  it('gestes : réponses sans marque et résolution changée', () => {
    const lu = Object.assign(new Commentaire(), { bSolved: true });
    lu.asc_addReply(Object.assign(new Commentaire(), { sText: 'De Grolot', m_sUserData: 'grolot:reponse:r1' }));
    lu.asc_addReply(Object.assign(new Commentaire(), { sText: 'Déjà envoyée', m_sUserData: 'grolot:envoyee:0' }));
    lu.asc_addReply(Object.assign(new Commentaire(), { sText: 'Nouvelle', sUserName: 'Moi', sOOTime: '5' }));
    lu.asc_addReply(Object.assign(new Commentaire(), { sText: '  ' }));
    expect(gestes(lu, { resolu: false, envoyees: [] })).toEqual({
      reponses: [{ auteur: 'Moi', date: 5, texte: 'Nouvelle' }],
      resolu: true,
    });
    expect(gestes(lu, { resolu: true, envoyees: [] }).resolu).toBeNull();
  });
});

describe('fils dans l’éditeur', () => {
  it('pose les fils sans historique, marqués, sur leur case ; le même ensemble ne change rien', () => {
    const { fils, ws, journal, historique } = installe();
    fils.definir({ fils: [FIL] });
    expect(journal).toEqual(['ajout 1:1']);
    expect(historique.TurnOff).toHaveBeenCalledTimes(1);
    expect(historique.coupe).toBe(0);
    const [pose] = ws.aComments;
    expect([pose.m_sUserData, pose.sUserName, pose.sOOTime, pose.bDocument]).toEqual([
      'grolot:fil:fil-a',
      'Maxime Durand',
      String(Date.parse(FIL.date)),
      false,
    ]);
    expect(pose.aReplies.map((r: Commentaire) => [r.m_sUserData, r.sText])).toEqual([
      ['grolot:reponse:rep-1', 'Relevé fait : 2,70 m'],
    ]);
    fils.definir({ fils: [structuredClone(FIL)] });
    expect(journal).toEqual(['ajout 1:1']);
  });

  it('un fil absent disparaît, fils: [] retire tout ; la note reste', () => {
    const { fils, ws, journal } = installe();
    ws.aComments.push(note(3, 1, 'Note du métreur'));
    fils.definir({ fils: [FIL] });
    fils.definir({ fils: [] });
    expect(journal).toEqual(['ajout 1:1', 'retrait c1']);
    expect(ws.aComments.map((c: Commentaire) => c.sText)).toEqual(['Note du métreur']);
  });

  it('une case qui porte une note ne reçoit pas le fil ; une case inconnue non plus', () => {
    const { fils, ws, journal } = installe({ 'l2:c2': { wsId: 'ws1', ligne: 1, colonne: 1 }, 'l9:c2': null });
    ws.aComments.push(note(1, 1, 'Note'));
    fils.definir({ fils: [FIL, { ...FIL, id: 'fil-b', ligne: 'l9' }] });
    expect(journal).toEqual([]);
  });

  it('structure pas encore lue : nouvel essai plus tard', () => {
    const cases: Record<string, CaseEditeur | undefined> = { 'l2:c2': undefined };
    const { fils, journal } = installe(cases);
    fils.definir({ fils: [FIL] });
    expect(journal).toEqual([]);
    cases['l2:c2'] = { wsId: 'ws1', ligne: 2, colonne: 1 };
    vi.advanceTimersByTime(400);
    expect(journal).toEqual(['ajout 2:1']);
  });

  it('fil déplacé par Grolot : retiré puis posé sur sa nouvelle case', () => {
    const cases: Record<string, CaseEditeur> = { 'l2:c2': { wsId: 'ws1', ligne: 1, colonne: 1 } };
    const { fils, journal } = installe(cases);
    fils.definir({ fils: [FIL] });
    cases['l2:c2'] = { wsId: 'ws1', ligne: 5, colonne: 1 };
    fils.reconcilier();
    expect(journal).toEqual(['ajout 1:1', 'retrait c1', 'ajout 5:1']);
  });

  it('réponse et résolution de l’utilisateur : envoyées, montrées, puis remises par le host:comments suivant', () => {
    const { fils, ws, envoyer, rappels } = installe();
    fils.definir({ fils: [FIL] });
    const [pose] = ws.aComments;
    // Geste de l'éditeur : réponse ajoutée et fil résolu, sans marque.
    pose.bSolved = true;
    pose.asc_addReply(Object.assign(new Commentaire(), { sText: 'Je passe demain', sUserName: 'Moi' }));
    rappels.asc_onChangeCommentData(pose.nId, pose);
    expect(envoyer.mock.calls).toEqual([
      ['sheet:comment-reply', { fil: 'fil-a', texte: 'Je passe demain' }],
      ['sheet:comment-resolve', { fil: 'fil-a', resolu: true }],
    ]);
    vi.advanceTimersByTime(0);
    expect(ws.aComments[0].aReplies.map((r: Commentaire) => r.m_sUserData)).toEqual([
      'grolot:reponse:rep-1',
      'grolot:envoyee:0',
    ]);
    expect(ws.aComments[0].bSolved).toBe(true);
    // Rappel suivant sur le même état : rien ne repart.
    rappels.asc_onChangeCommentData(pose.nId, ws.aComments[0]);
    expect(envoyer).toHaveBeenCalledTimes(2);
    // Grolot n'a rien pris : le fil revient tel que servi.
    fils.definir({ fils: [FIL] });
    expect([ws.aComments[0].bSolved, ws.aComments[0].aReplies.length]).toEqual([false, 1]);
  });

  it('texte de Grolot changé ou fil supprimé : remis tel que servi, sans envoi', () => {
    const { fils, ws, envoyer, rappels } = installe();
    fils.definir({ fils: [FIL] });
    const [pose] = ws.aComments;
    pose.sText = 'Texte changé';
    pose.aReplies = [];
    rappels.asc_onChangeCommentData(pose.nId, pose);
    vi.advanceTimersByTime(0);
    expect(vueLue(ws.aComments[0])).toEqual(vueVoulue(FIL));
    ws.aComments = [];
    rappels.asc_onRemoveComment(pose.nId);
    vi.advanceTimersByTime(0);
    expect(vueLue(ws.aComments[0])).toEqual(vueVoulue(FIL));
    expect(envoyer).not.toHaveBeenCalled();
  });

  it('un fichier enregistré ne porte pas les fils ; l’éditeur les garde', () => {
    const { fils, ws, win, telecharger } = installe();
    ws.aComments.push(note(3, 1, 'Note'));
    fils.definir({ fils: [FIL] });
    expect(win.Asc.editor.asc_DownloadAs({})).toEqual(['Note']);
    expect(telecharger).toHaveBeenCalledWith({});
    expect(ws.aComments.map((c: Commentaire) => c.sText)).toEqual(['Note', FIL.texte]);
  });

  it('nouveau fichier : les fils servis ne valent plus', () => {
    const { fils, journal } = installe();
    fils.oublier();
    fils.reconcilier();
    expect(journal).toEqual([]);
  });
});
