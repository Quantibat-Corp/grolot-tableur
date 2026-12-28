import { describe, expect, it, vi } from 'vitest';
import {
  Annulation,
  effetDunDeplacement,
  feuillesDisposees,
  garderCeQuiSeRetablit,
  renoncer,
} from '../../lib/grolot/annulation';
import type { Operation } from '../../lib/grolot/ombre';

describe('ce que Ctrl+Z défait après une écriture de Grolot', () => {
  /** Pile du moteur : un geste neuf efface ceux à refaire. */
  const pile = (Points: string[], Index: number) => ({
    Points,
    Index,
    ForceSave: false,
    _sendCanUndoRedo: vi.fn(),
    Clear() {
      this.Points.length = 0;
      this.Index = -1;
      this.ForceSave = false;
    },
    ecrire(point: string) {
      this.Points[(this.Index += 1)] = point;
      this.Points.length = this.Index + 1;
    },
  });

  it('les gestes d’avant, et ceux à refaire, sans l’écriture', () => {
    const historique = pile(['un', 'deux', 'refaire'], 1);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer('sortir');
    expect([historique.Points, historique.Index]).toEqual([['un', 'deux', 'refaire'], 1]);
    expect(historique._sendCanUndoRedo).toHaveBeenCalledOnce();
    expect(historique.ForceSave).toBe(true);
  });

  it('l’écriture comme les gestes d’avant quand elle reste', () => {
    const historique = pile(['un', 'refaire'], 0);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer('rester');
    expect([historique.Points, historique.Index, historique.ForceSave]).toEqual([['un', 'Grolot'], 1, true]);
  });

  it('plus rien quand elle efface', () => {
    const historique = pile(['un', 'deux'], 1);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer('effacer');
    expect([historique.Points, historique.Index, historique.ForceSave]).toEqual([[], -1, true]);
  });
});

describe('effet d’un déplacement sur la pile', () => {
  const ombre = {
    parId: (id: string) =>
      id === 'f'
        ? {
            cellules: new Map([
              ['pleine|a', { t: 's', v: 'Texte' }],
              ['notee|a', { t: 's', v: '', n: 'Note' }],
              ['calculee|a', { t: 'n', v: '', f: '=A1' }],
              ['vide|a', { t: 's', v: '', s: { b: true } }],
              ['pleine|vierge', { t: 's', v: '', s: { b: true } }],
            ]),
          }
        : undefined,
  } as never;
  const lignes = (...ids: string[]) => ({ op: 'lignes.supprimer', feuille: 'f', ids });
  const ajoutee = { op: 'lignes.inserer', feuille: 'f', position: 0, ids: ['neuve'] };

  it.each<[string, Operation[], string]>([
    ['ligne vide retirée', [lignes('vide', 'inconnue')], 'rester'],
    ['colonne vide retirée', [{ op: 'colonnes.supprimer', feuille: 'f', ids: ['vierge'] }], 'rester'],
    ['ligne ajoutée d’ici par la page', [{ ...ajoutee, decaler: true }], 'rester'],
    ['ligne ajoutée ailleurs', [ajoutee], 'effacer'],
    ['ligne remplie retirée', [lignes('vide', 'pleine')], 'effacer'],
    ['ligne qui porte une note', [lignes('notee')], 'effacer'],
    ['ligne qui porte une formule', [lignes('calculee')], 'effacer'],
    ['colonne remplie retirée', [{ op: 'colonnes.supprimer', feuille: 'f', ids: ['a'] }], 'effacer'],
    ['autre changement dans la même demande', [lignes('vide'), { op: 'cellules.ecrire', feuille: 'f' }], 'effacer'],
    ['feuille rangée', [{ op: 'feuille.modifier', feuille: 'f', position: 1 }], 'effacer'],
  ])('%s', (_titre, operations, effet) => {
    expect(effetDunDeplacement(operations, ombre)).toBe(effet);
  });
});

describe('gestes à rétablir', () => {
  it('une transaction ouverte et fermée en rejouant un geste ne se termine qu’avec lui, même en échec', () => {
    const fermetures: number[] = [];
    const historique = {
      Transaction: 0,
      private_UndoPoint(echoue: boolean) {
        this.Transaction += 1;
        this.Transaction -= 1;
        fermetures.push(this.Transaction);
        if (echoue) throw new Error('geste illisible');
        return 'défait';
      },
    };
    garderCeQuiSeRetablit(historique);
    expect(historique.private_UndoPoint(false)).toBe('défait');
    expect(() => historique.private_UndoPoint(true)).toThrow('geste illisible');
    expect([fermetures, historique.Transaction]).toEqual([[1, 1], 0]);
  });
});

describe('feuilles dont une écriture change les fusions, les volets ou le masquage', () => {
  const [fusion, autre] = [
    { l1: 'a', c1: 'b', l2: 'a', c2: 'c' },
    { l1: 'd', c1: 'b', l2: 'd', c2: 'c' },
  ];
  const feuille = { wsId: '1', fusions: [fusion, autre], volets: { l: 1 }, masquee: true };
  const ombre = { parId: (id: string) => (id === 'f' ? feuille : undefined) } as never;

  it.each<[Operation, string[]]>([
    [{ op: 'feuille.modifier', feuille: 'f', fusions: [] }, ['1']],
    [{ op: 'feuille.modifier', feuille: 'f', volets: null }, ['1']],
    [{ op: 'feuille.modifier', feuille: 'f', validations: [] }, []],
    [{ op: 'feuille.modifier', feuille: 'f', masquee: false }, ['1']],
    [{ op: 'feuille.modifier', feuille: 'f', fusions: [autre, fusion] }, []],
    [{ op: 'feuille.modifier', feuille: 'f', volets: { l: 1, c: 0 } }, []],
    [{ op: 'feuille.modifier', feuille: 'f', masquee: true }, []],
    [{ op: 'feuille.modifier', feuille: 'f', fusions: [autre, fusion], volets: { l: 2 } }, ['1']],
    [{ op: 'feuille.modifier', feuille: 'inconnue', fusions: [] }, []],
    [{ op: 'feuille.modifier', feuille: 'f', nom: 'N' }, []],
    [{ op: 'ligne.modifier', ligne: 'l', masquee: true }, []],
    [{ op: 'cellules.ecrire', feuille: 'f', cellules: [] }, []],
  ])('%j : %j', (operation, attendues) => {
    expect([...feuillesDisposees([operation], ombre)]).toEqual(attendues);
  });

  it('ou les seules listes', () => {
    const operations = [
      { op: 'feuille.modifier', feuille: 'f', validations: [] },
      { op: 'feuille.modifier', feuille: 'g', fusions: [] },
    ];
    const deux = { parId: (id: string) => ({ wsId: id }) } as never;
    expect([...feuillesDisposees(operations, deux, ['validations'])]).toEqual(['f']);
  });
});

describe('gestes faits avant une écriture de Grolot', () => {
  const [Case, Feuille, MiseEnPage] = [{}, {}, {}];
  const win = {
    AscCH: { historyitem_Worksheet_ChangeMerge: 5, historyitem_Worksheet_SetTopLeftCell: 55 },
    AscCommonExcel: { g_oUndoRedoCell: Case, g_oUndoRedoWorksheet: Feuille, g_oUndoRedoLayout: MiseEnPage },
  };
  const geste = (Class: object, SheetId: string | null, Type = 5) => ({ Items: [{ Class, SheetId, Type }] });
  const releves = (...Points: object[]) => new Annulation({ Points, Index: Points.length - 1 });

  it.each([
    ['une case de cette feuille', geste(Case, '1'), false],
    ['une fusion de cette feuille', geste(Feuille, '1'), true],
    ['une fusion d’une autre feuille', geste(Feuille, '2'), false],
    ['le défilement', geste(Feuille, '1', 55), false],
    ['la mise en page', geste(MiseEnPage, '1'), false],
    ['le classeur', geste({}, null), true],
  ])('concernent sa disposition : %s', (_titre, fait, attendu) => {
    expect(releves(fait).concernent(win, new Set(['1']))).toBe(attendu);
    expect(releves(fait).concernent(win, new Set())).toBe(false);
  });

  it('sortent de la pile sans effet, à défaire comme à refaire', () => {
    const [un, deux, refaire, vide] = [1, 2, 3, 4].map((rang) => ({ Items: [], rang }));
    const historique = { Points: [un, vide, deux, refaire], Index: 2, _sendCanUndoRedo: vi.fn() };
    const annulation = new Annulation(historique);
    annulation.oublier(new Set([vide, refaire]));
    annulation.terminer('sortir');
    expect([historique.Points, historique.Index]).toEqual([[un, deux], 1]);
  });
});

describe('geste auquel on renonce', () => {
  const pile = () => ({
    Points: ['un', 'deux', 'trois', 'quatre'],
    Index: 1,
    ForceSave: false,
    _sendCanUndoRedo: vi.fn(),
  });

  it.each<[string, boolean, string[], number]>([
    ['ne se défait plus : ceux à refaire restent', true, ['trois', 'quatre'], -1],
    ['ne se refait plus : ceux à défaire restent', false, ['un', 'deux'], 1],
  ])('%s', (_titre, annuler, gestes, rang) => {
    const historique = pile();
    renoncer(historique, annuler);
    expect([historique.Points, historique.Index, historique.ForceSave]).toEqual([gestes, rang, true]);
    expect(historique._sendCanUndoRedo).toHaveBeenCalledOnce();
  });
});
