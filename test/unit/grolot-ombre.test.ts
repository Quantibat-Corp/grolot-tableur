import { describe, expect, it } from 'vitest';
import type { CelluleLue } from '../../lib/grolot/editeur';
import { celluleEgale, depuisDb, Ombre, type Structure } from '../../lib/grolot/ombre';
import { Reecriture } from '../../lib/grolot/references';
import { feuilleLue } from './feuille-lue';

describe('Grolot shadow workbook', () => {
  it('creates a sheet with its rows, columns and cells', () => {
    const ombre = new Ombre();
    const { feuille, ops } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'N°' }, '1:1': { t: 'n', v: '12' } }));
    expect(ops.map((op) => op.op)).toEqual(['feuille.creer', 'lignes.inserer', 'colonnes.inserer', 'cellules.ecrire']);
    expect(feuille.lignes).toHaveLength(2);
    expect(ombre.exporter(feuille).cellules).toHaveLength(2);
  });

  it('reports only changed and cleared cells', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '0:1': { t: 'n', v: '1' } }));
    const ops = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'b' } }, { lignes: 1, colonnes: 2 }));
    expect(ops).toHaveLength(1);
    const ecritures = ops[0].cellules;
    expect(ecritures).toHaveLength(2);
    expect(ecritures.find((c: any) => c.c === feuille.colonnes[0]).v).toBe('b');
    expect(ecritures.find((c: any) => c.c === feuille.colonnes[1]).v).toBe('');
  });

  it('keeps cell identity across an inserted row', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '1:0': { t: 's', v: 'b' } }));
    const ligneB = feuille.lignes[1];
    const ops: any[] = [];
    ombre.structure({ type: 'lignes+', ws: 'ws-1', position: 1, nombre: 1 }, ops);
    expect(ops[0]).toMatchObject({ op: 'lignes.inserer', position: 1 });
    expect(feuille.lignes[2]).toBe(ligneB);
    const ecarts = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'a' }, '2:0': { t: 's', v: 'b' } }));
    expect(ecarts).toEqual([]);
  });

  it('drops the cells of deleted columns', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '0:1': { t: 's', v: 'b' } }));
    const ops: any[] = [];
    ombre.structure({ type: 'colonnes-', ws: 'ws-1', debut: 0, fin: 0 }, ops);
    expect(ops[0].op).toBe('colonnes.supprimer');
    expect(ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'b' } }))).toEqual([]);
  });

  it('compares formulas by text and numbers by value', () => {
    expect(celluleEgale({ t: 'n', v: '1', f: '=A1' }, { t: 'n', v: '2', f: '=a1' })).toBe(true);
    expect(celluleEgale({ t: 'n', v: '125' }, { t: 'n', v: '125.0' })).toBe(true);
    expect(celluleEgale({ t: 's', v: 'x', s: { b: true } }, { t: 's', v: 'x' })).toBe(false);
  });

  it('sends a removed style, note or link as empty so that Grolot drops it', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(
      feuilleLue({
        '0:0': { t: 's', v: 'a', s: { b: true }, n: 'note', h: 'https://exemple.fr' },
        '0:1': { t: 's', v: 'b', s: { i: true } },
      }),
    );
    const ops = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'a' } }, { lignes: 1, colonnes: 2 }));
    const [a, b] = ops[0].cellules;
    expect(a).toEqual({
      l: feuille.lignes[0],
      c: feuille.colonnes[0],
      t: 's',
      v: 'a',
      s: {},
      n: '',
      h: '',
      r: 'contenu',
    });
    expect(b).toEqual({ l: feuille.lignes[0], c: feuille.colonnes[1], t: 's', v: '', s: {} });
  });

  it('says which part of a cell nobody touched', () => {
    const gras = { b: true };
    const envoi = (avant: CelluleLue | null, apres: CelluleLue | null, geste?: 'inserer' | 'retirer') => {
      const ombre = new Ombre();
      const { feuille } = ombre.creer(feuilleLue(avant ? { '0:0': avant } : {}, { lignes: 1, colonnes: 1 }));
      const gestes: Record<string, Structure> = {
        inserer: { type: 'lignes+', ws: feuille.wsId, position: 1, nombre: 1 },
        retirer: { type: 'lignes-', ws: feuille.wsId, debut: 4, fin: 4 },
      };
      ombre.reecriture = geste ? new Reecriture(ombre.feuilles, [gestes[geste]]) : null;
      const [op] = ombre.ecarts(feuille, feuilleLue(apres ? { '0:0': apres } : {}, { lignes: 1, colonnes: 1 }));
      const { l: _l, c: _c, ...reste } = op.cellules[0];
      return reste;
    };
    const formule = (f: string, suite = {}): CelluleLue => ({ t: 'n', v: '1', f, ...suite });
    // Mise en forme seule, même quand le résultat de la formule vient de changer.
    expect(envoi({ t: 'n', v: '20' }, { t: 'n', v: '20', s: gras })).toEqual({
      t: 'n',
      v: '20',
      s: gras,
      r: 'contenu',
    });
    expect(envoi(null, { t: 's', v: '', s: gras })).toEqual({ t: 's', v: '', s: gras, r: 'contenu' });
    expect(envoi(formule('=B1'), { ...formule('=B1'), v: '2', n: 'vu' })).toMatchObject({ n: 'vu', r: 'contenu' });
    const etendue = formule('=SEQUENCE(1)', { m: '1x1d' });
    expect(envoi(etendue, { ...etendue, s: gras })).toMatchObject({ s: { b: true, mat: '1x1d' }, r: 'contenu' });
    // Formule récrite par l'éditeur : sa mise en forme n'est pas redite. La même, tapée, est une saisie.
    expect(envoi(formule('=B5*2', { s: gras }), formule('=B6*2', { s: gras }), 'inserer')).toEqual({
      t: 'n',
      v: '1',
      f: '=B6*2',
      r: 'contenu',
    });
    expect(envoi(formule('=B5*2'), formule('=#REF!*2'), 'retirer')).toMatchObject({ r: 'contenu' });
    // Ligne lue retirée, puis formule retapée pour en lire une autre, ou la même place : c'est une saisie.
    for (const f of ['=B4*2', '=B5*2'])
      expect(envoi(formule('=B5*2'), { ...formule(f), v: '3' }, 'retirer')).not.toHaveProperty('r');
    expect(envoi(formule('=B5*2', { s: gras }), formule('=B6*2', { s: gras }))).toMatchObject({ s: gras, r: 'forme' });
    expect(envoi(formule('=B5*2'), formule('=B6*3'), 'inserer')).not.toHaveProperty('r');
    // Saisie : la mise en forme qu'elle garde, quand il y en a une.
    const note = { n: 'vu', h: 'https://exemple.fr' };
    expect(envoi({ t: 'n', v: '1', ...note }, { t: 'n', v: '2', ...note })).toEqual({
      t: 'n',
      v: '2',
      ...note,
      r: 'forme',
    });
    expect(envoi({ t: 'n', v: '1', s: gras }, { t: 's', v: '', s: gras })).toEqual({
      t: 's',
      v: '',
      s: gras,
      r: 'forme',
    });
    expect(envoi({ t: 'n', v: '1' }, { t: 'n', v: '2' })).toEqual({ t: 'n', v: '2' });
    expect(envoi({ t: 'n', v: '1' }, { t: 'n', v: '2', s: gras })).toEqual({ t: 'n', v: '2', s: gras });
    expect(envoi({ t: 'n', v: '1', s: gras }, null)).toEqual({ t: 's', v: '', s: {} });
    // L'étendue part avec sa formule, dans la mise en forme, que personne n'a touchée.
    expect(envoi({ t: 'n', v: '1', s: gras }, { ...etendue, s: gras })).toMatchObject({
      s: { b: true, mat: '1x1d' },
      r: 'forme',
    });
    expect(envoi({ t: 'n', v: '1' }, etendue)).toMatchObject({ s: { mat: '1x1d' }, r: 'forme' });
    expect(envoi(etendue, { t: 'n', v: '5' })).toEqual({ t: 'n', v: '5', s: {}, r: 'forme' });
    // Sans mise en forme à dire, elle part seule : Grolot l'oublierait avec l'ancienne écriture de la formule.
    const seule = { t: 'n', v: '1', f: etendue.f, m: '1x1d', r: 'contenu' };
    expect(envoi(etendue, { ...etendue, n: 'vu' })).toEqual({ ...seule, n: 'vu' });
    for (const m of ['3x1', '3x1d'])
      expect(envoi(formule('=B5:B7*2', { m, s: gras }), formule('=B6:B8*2', { m, s: gras }), 'inserer')).toEqual({
        ...seule,
        f: '=B6:B8*2',
        m,
      });
    expect(envoi(formule('=B5:B7*2', { m: '3x1' }), formule('=B6:B8*2'), 'inserer')).toEqual({
      t: 'n',
      v: '1',
      f: '=B6:B8*2',
      s: {},
      r: 'contenu',
    });
    // Une note posée ne redit ni la mise en forme ni le lien.
    expect(envoi({ t: 'n', v: '1', s: gras, h: note.h }, { t: 'n', v: '1', s: gras, ...note })).toEqual({
      t: 'n',
      v: '1',
      n: 'vu',
      r: 'contenu',
    });
  });

  it('sends notes, links and the full style of a changed cell', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' } }));
    const style = { b: true, fn: 'Arial', bd: { b: ['thin', '000000'] as ['thin', string] } };
    const ops = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'a', s: style, n: 'à revoir' } }));
    expect(ops[0].cellules[0]).toMatchObject({ s: style, n: 'à revoir' });
    expect(ops[0].cellules[0]).not.toHaveProperty('h');
    expect(ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'a', s: { ...style }, n: 'à revoir' } }))).toEqual(
      [],
    );
  });

  it('sends merges and frozen panes by row and column ids, only when they change', () => {
    const ombre = new Ombre();
    const lue = feuilleLue(
      { '0:0': { t: 's', v: 'Titre' }, '3:3': { t: 'n', v: '1' } },
      {
        fusions: [{ r1: 0, c1: 0, r2: 0, c2: 3 }],
        volets: { l: 2 },
      },
    );
    const { feuille, ops } = ombre.creer(lue);
    const modif = ops.find((op) => op.op === 'feuille.modifier');
    expect(modif?.fusions).toEqual([
      { l1: feuille.lignes[0], c1: feuille.colonnes[0], l2: feuille.lignes[0], c2: feuille.colonnes[3] },
    ]);
    expect(modif?.volets).toEqual({ l: 2 });
    expect(ombre.ecarts(feuille, lue)).toEqual([]);
    const sans = ombre.ecarts(feuille, { ...lue, fusions: [], volets: {} });
    expect(sans).toEqual([{ op: 'feuille.modifier', feuille: feuille.id, fusions: [], volets: {} }]);
  });

  it('forgets a merge whose bound row is deleted, as Grolot does', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(
      feuilleLue(
        { '0:0': { t: 's', v: 'a' }, '2:1': { t: 's', v: 'b' } },
        { fusions: [{ r1: 1, c1: 0, r2: 2, c2: 1 }] },
      ),
    );
    const ops: any[] = [];
    ombre.structure({ type: 'lignes-', ws: 'ws-1', debut: 2, fin: 2 }, ops);
    expect(feuille.fusions).toEqual([]);
  });

  it('sends outline levels of rows and columns', () => {
    const ombre = new Ombre();
    const { feuille, ops } = ombre.creer(
      feuilleLue(
        { '2:1': { t: 's', v: 'a' } },
        { niveauxLignes: new Map([[1, 2]]), niveauxColonnes: new Map([[0, 1]]) },
      ),
    );
    expect(ops).toContainEqual({ op: 'ligne.modifier', ligne: feuille.lignes[1], o: 2 });
    expect(ops).toContainEqual({ op: 'colonne.modifier', colonne: feuille.colonnes[0], o: 1 });
    const exporte = ombre.exporter(feuille);
    expect(exporte.lignes[1]).toEqual({ id: feuille.lignes[1], h: null, m: false, o: 2 });
    expect(exporte.lignes[0]).not.toHaveProperty('o');
    const ecarts = ombre.ecarts(feuille, feuilleLue({ '2:1': { t: 's', v: 'a' } }));
    expect(ecarts).toEqual([
      { op: 'ligne.modifier', ligne: feuille.lignes[1], o: 0 },
      { op: 'colonne.modifier', colonne: feuille.colonnes[0], o: 0 },
    ]);
  });

  it('exports merges, panes, notes and links for the creation of the workbook', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(
      feuilleLue(
        { '0:0': { t: 's', v: '', n: 'note' } },
        { fusions: [{ r1: 0, c1: 0, r2: 1, c2: 1 }], volets: { c: 1 }, lignes: 2, colonnes: 2 },
      ),
    );
    const exporte = ombre.exporter(feuille);
    expect(exporte.fusions).toHaveLength(1);
    expect(exporte.volets).toEqual({ c: 1 });
    expect(exporte.cellules).toEqual([{ l: feuille.lignes[0], c: feuille.colonnes[0], t: 's', v: '', n: 'note' }]);
  });

  it('sends to Grolot the file formatting it did not know yet', () => {
    const ombre = new Ombre();
    const lue = feuilleLue(
      {
        '0:0': { t: 's', v: 'a', s: { b: true, bd: { b: ['thin', '000000'] } } },
        '1:0': { t: 's', v: '', s: { fill: 'FFFF00' } },
      },
      { fusions: [{ r1: 0, c1: 0, r2: 0, c2: 1 }], colonnes: 2 },
    );
    const { feuille } = ombre.creer(lue);
    ombre.absorber(feuille, lue);
    ombre.reprendreMiseEnForme(feuille, {
      cellules: [{ l: feuille.lignes[0], c: feuille.colonnes[0], t: 's', v: 'a', s: { b: true } }],
      fusions: [],
      volets: {},
      lignes: feuille.lignes.map((id) => ({ id })),
      colonnes: feuille.colonnes.map((id) => ({ id })),
    });
    const ops = ombre.ecarts(feuille, lue);
    expect(ops.find((op) => op.op === 'feuille.modifier')?.fusions).toHaveLength(1);
    const cellules = ops.find((op) => op.op === 'cellules.ecrire')?.cellules;
    expect(cellules).toHaveLength(2);
    expect(cellules[0].s).toEqual({ b: true, bd: { b: ['thin', '000000'] } });
  });
});

describe('cases qu’une formule sur plusieurs cases remplit', () => {
  const SUITE = '=SUITE(3)';
  const suite = (v: string, m?: string): CelluleLue => ({ t: 'n', v, f: SUITE, ...(m ? { m } : {}) });
  /** Ce qui part, par opération et par ligne : la formule, son étendue, ou le contenu de la case. */
  const envoi = (avant: Record<string, CelluleLue>, apres: Record<string, CelluleLue>) => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue(avant, { lignes: 4, colonnes: 1 }));
    return ombre
      .ecarts(feuille, feuilleLue(apres, { lignes: 4, colonnes: 1 }))
      .map(({ op, cellules }) => [
        op,
        (cellules as any[]).map(({ l, v, f, s, m }) => [feuille.lignes.indexOf(l), f ?? v, s?.mat || m || undefined]),
      ]);
  };

  it('vides jusque-là, elles partent comme un résultat', () => {
    expect(envoi({ '0:0': suite('1', '1x1d') }, { '0:0': suite('1', '2x1d'), '1:0': suite('2') })).toEqual([
      [
        'cellules.resultats',
        [
          [0, SUITE, '2x1d'],
          [1, SUITE, undefined],
        ],
      ],
    ]);
  });

  it('libérées d’une même formule à elles, elles partent vidées, puis comme un résultat', () => {
    const avant = { '0:0': suite('#SPILL!', '1x1d'), '1:0': suite('1', '1x1'), '2:0': suite('1', '1x1d') };
    const apres = { '0:0': suite('1', '3x1d'), '1:0': suite('2'), '2:0': suite('3') };
    expect(envoi(avant, apres)).toEqual([
      [
        'cellules.ecrire',
        [
          [1, '', undefined],
          [2, '', undefined],
        ],
      ],
      [
        'cellules.resultats',
        [
          [0, SUITE, '3x1d'],
          [1, SUITE, undefined],
          [2, SUITE, undefined],
        ],
      ],
    ]);
  });

  describe('prises par une formule qui reste où elle est', () => {
    const [OP, RESULTATS] = ['cellules.ecrire', 'cellules.resultats'];
    const fin = { '3:0': { t: 'n', v: '9' } } as const;

    it('à une autre formule : la première case part avec elles, avec son étendue', () => {
      const autre = { t: 'n', v: '7', f: '=A9' } as const;
      const avant = { '0:0': suite('#SPILL!', '1x1d'), '1:0': autre, ...fin };
      const apres = { '0:0': suite('1', '3x1d'), '1:0': suite('2'), '2:0': suite('3'), ...fin };
      expect(envoi(avant, apres)).toEqual([
        [
          OP,
          [
            [1, SUITE, undefined],
            [0, SUITE, '3x1d'],
          ],
        ],
        [
          RESULTATS,
          [
            [0, SUITE, '3x1d'],
            [2, SUITE, undefined],
          ],
        ],
      ]);
    });

    it('à la même formule posée ailleurs et toujours là : dites, bien que leur texte n’ait pas changé', () => {
      const f = '=CARRE(2)';
      const case_ = (v: string, m?: string): CelluleLue => ({ t: 'n', v, f, ...(m ? { m } : {}) });
      const genee = { t: 'e', v: '#SPILL!', f, m: '1x1d' } as const;
      const avant = {
        '0:1': genee,
        '1:0': case_('1', '2x2d'),
        '1:1': case_('2'),
        '2:0': case_('3'),
        '2:1': case_('4'),
      };
      const apres = {
        '0:1': case_('1', '2x2d'),
        '0:2': case_('2'),
        '1:0': genee,
        '1:1': case_('3'),
        '1:2': case_('4'),
      };
      const ombre = new Ombre();
      const { feuille } = ombre.creer(feuilleLue(avant, { lignes: 3, colonnes: 3 }));
      const dites = ombre
        .ecarts(feuille, feuilleLue(apres, { lignes: 3, colonnes: 3 }))
        .map(({ op, cellules }) => [
          op,
          (cellules as any[]).map((c) => [
            `${feuille.lignes.indexOf(c.l)}:${feuille.colonnes.indexOf(c.c)}`,
            c.f ?? null,
            c.s?.mat || c.m || '',
          ]),
        ]);
      expect(dites).toEqual([
        [
          OP,
          [
            ['1:1', f, ''],
            ['0:1', f, '2x2d'],
          ],
        ],
        [
          RESULTATS,
          [
            ['0:1', f, '2x2d'],
            ['0:2', f, ''],
            ['1:0', f, '1x1d'],
            ['1:2', f, ''],
            ['2:0', '', ''],
            ['2:1', '', ''],
          ],
        ],
      ]);
    });

    it('redites quand elle retrouve la taille qu’elle avait : Grolot les a vidées entre-temps', () => {
      const ombre = new Ombre();
      const etat = (...valeurs: string[]) =>
        feuilleLue(
          Object.fromEntries(valeurs.map((v, r) => [`${r}:0`, suite(v, r ? undefined : `${valeurs.length}x1d`)])),
          { lignes: 4, colonnes: 1 },
        );
      const { feuille } = ombre.creer(etat('1', '2', '3'));
      // Une réponse de Grolot, partie avant qu'il apprenne la réduction, rend la dernière case à la copie.
      feuille.cellules.set(`${feuille.lignes[0]}|${feuille.colonnes[0]}`, suite('1', '2x1d'));
      const [{ op, cellules }] = ombre.ecarts(feuille, etat('1', '2', '3'));
      expect(op).toBe(RESULTATS);
      expect((cellules as any[]).map(({ l, f, m }) => [feuille.lignes.indexOf(l), f, m])).toEqual([
        [0, SUITE, '3x1d'],
        [2, SUITE, ''],
      ]);
    });
  });
});

describe('étendue récrite, dont la même formule remplit les cases depuis une autre', () => {
  const f = '=SEQUENCE(3)';
  const n = (v: string, m?: string): CelluleLue => ({ t: 'n', v, f, ...(m ? { m } : {}) });
  const colonne = (...cases: [ligne: number, cellule: CelluleLue][]) =>
    feuilleLue(Object.fromEntries(cases.map(([l, cellule]) => [`${l}:0`, cellule])), { lignes: 5, colonnes: 1 });
  /** Écarts par opération : pour chaque ligne envoyée, sa formule si elle est dite, puis sa valeur. */
  const envoi = (avant: ReturnType<typeof colonne>, apres: ReturnType<typeof colonne>) => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(avant);
    const ops = ombre.ecarts(feuille, apres);
    return Object.fromEntries(
      ops.map(({ op, cellules }) => [
        op.replace('cellules.', ''),
        Object.fromEntries(
          cellules.map(({ l, f: formule, v }: any) => [feuille.lignes.indexOf(l), [formule ?? 'même formule', v]]),
        ),
      ]),
    );
  };

  it('effacée : ses autres cases, que Grolot vide avec elle, repartent avec leur formule', () => {
    const avant = colonne([0, n('#SPILL!', '1x1d')], [1, n('1', '3x1d')], [2, n('2')], [3, n('3')]);
    const { ecrire, resultats } = envoi(avant, colonne([0, n('1', '3x1d')], [1, n('2')], [2, n('3')]));
    expect(Object.keys(ecrire)).toEqual(['1']);
    expect(resultats).toEqual({ 0: [f, '1'], 1: [f, '2'], 2: [f, '3'], 3: ['', ''] });
  });

  it('même quand leur valeur n’a pas changé', () => {
    const egale = (m?: string): CelluleLue => ({ ...n('7', m), f: '=SEQUENCE(3,1,7,0)' });
    const avant = colonne([0, egale('1x1d')], [1, egale('3x1d')], [2, egale()], [3, egale()]);
    const { resultats } = envoi(avant, colonne([0, egale('3x1d')], [1, egale()], [2, egale()]));
    expect(resultats[2]).toEqual(['=SEQUENCE(3,1,7,0)', '7']);
  });

  it('seulement recalculée, elle n’en redit que les valeurs', () => {
    const avant = colonne([0, n('1', '3x1d')], [1, n('2')], [2, n('3')]);
    const envoyes = envoi(avant, colonne([0, n('1', '3x1d')], [1, n('5')], [2, n('9')], [4, { t: 's', v: 'x' }]));
    expect(envoyes.resultats).toEqual({ 1: ['même formule', '5'], 2: ['même formule', '9'] });
  });
});

describe('tailles et styles déjà connus', () => {
  it('une hauteur et une largeur changées partent une fois, puis leur retour à la taille d’origine', () => {
    const ombre = new Ombre();
    const cellules = { '0:0': { t: 's', v: 'a' } };
    const { feuille } = ombre.creer(feuilleLue(cellules));
    const haute = feuilleLue(cellules, { hauteurs: new Map([[0, 30]]), largeurs: new Map([[0, 90]]) });
    expect(ombre.ecarts(feuille, haute)).toMatchObject([{ hauteur: 30 }, { largeur: 90 }]);
    expect(ombre.ecarts(feuille, haute)).toEqual([]);
    expect(ombre.ecarts(feuille, feuilleLue(cellules))).toMatchObject([{ hauteur: null }, { largeur: null }]);
  });

  it('reprend une cellule enregistrée sans mise en forme', () => {
    const ombre = new Ombre();
    const lue = feuilleLue({ '0:0': { t: 's', v: 'a' } });
    const { feuille } = ombre.creer(lue);
    const [l, c] = [feuille.lignes[0], feuille.colonnes[0]];
    ombre.reprendreMiseEnForme(feuille, {
      cellules: [{ l, c, t: 's', v: 'a' }],
      lignes: [{ id: l }],
      colonnes: [{ id: c }],
    });
    expect(ombre.ecarts(feuille, lue)).toEqual([]);
  });

  it('lit une étendue dite seule, sans mise en forme', () => {
    const lue = depuisDb({ l: 'l', c: 'c', t: 'n', v: '1', f: '=A1:A3*2', m: '3x1d' });
    expect(lue).toEqual({ t: 'n', v: '1', f: '=A1:A3*2', m: '3x1d' });
  });

  it('ignore une étendue sans formule', () => {
    expect(depuisDb({ l: 'l', c: 'c', t: 'n', v: '1', s: { mat: '3x1' } })).toEqual({ t: 'n', v: '1', s: {} });
  });
});

describe('bornes que la copie n’a pas', () => {
  const bornes = { r1: 0, c1: 0, r2: 1, c2: 1 };
  const ailleurs = (['r1', 'c1', 'r2', 'c2'] as const).map((borne) => ({ ...bornes, [borne]: 9 }));
  const lie = () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '1:1': { t: 's', v: 'x' } }));
    const [l1, l2] = feuille.lignes;
    const [c1, c2] = feuille.colonnes;
    return { ombre, feuille, db: { l1, c1, l2, c2 } };
  };

  it('écarte la fusion et la liste dont une borne manque, garde celles de la première case', () => {
    const { ombre, feuille, db } = lie();
    const listes = [bornes, ...ailleurs].map((plage) => ({ ...plage, valeurs: ['Oui'] }));
    const lue = feuilleLue({ '1:1': { t: 's', v: 'x' } }, { fusions: [bornes, ...ailleurs], validations: listes });
    ombre.absorber(feuille, lue);
    expect([feuille.fusions, feuille.validations]).toEqual([[db], [{ ...db, valeurs: ['Oui'] }]]);
    const inconnues = (['l1', 'c1', 'l2', 'c2'] as const).map((borne) => ({ ...db, [borne]: 'retirée' }));
    expect(ombre.plages(feuille, [db, ...inconnues])).toEqual([bornes]);
  });

  it('écarte la case d’une ligne ou d’une colonne inconnue, à la lecture comme à l’envoi', () => {
    const { ombre, feuille } = lie();
    const cellules = { '1:1': { t: 's', v: 'x' }, '1:7': { t: 's', v: 'y' }, '7:1': { t: 's', v: 'z' } };
    const lue = feuilleLue(cellules, { lignes: 2, colonnes: 2 });
    ombre.absorber(feuille, lue);
    expect(feuille.cellules.size).toBe(1);
    expect(ombre.ecarts(feuille, lue)).toEqual([]);
  });
});

describe('cellule de Grolot', () => {
  it('laisse en place ce qu’elle ne décrit pas et retire ce qui est vide', () => {
    expect(depuisDb({ l: 'l', c: 'c', t: 'n', v: '12' })).toEqual({ t: 'n', v: '12' });
    expect(depuisDb({ l: 'l', c: 'c', t: 'n', v: '12', s: null, n: null, h: null })).toEqual({ t: 'n', v: '12' });
    const vide = { t: 's', v: '', s: {}, n: '', h: '' };
    expect(depuisDb({ l: 'l', c: 'c', ...vide })).toEqual(vide);
    for (const v of ['VRAI', 'TRUE']) expect(depuisDb({ l: 'l', c: 'c', t: 'b', v })).toEqual({ t: 'b', v: 'VRAI' });
    const decrite = { t: 's', v: 'x', s: { b: true }, n: 'note' };
    expect(depuisDb({ l: 'l', c: 'c', ...decrite })).toEqual(decrite);
  });

  it('garde l’étendue d’une formule matricielle à l’aller, au retour, et la retire avec elle', () => {
    const ombre = new Ombre();
    const matrice = { t: 'n', v: '2', f: '=A2:A4*2', m: '3x1d', s: { b: true } };
    const { feuille, ops } = ombre.creer(feuilleLue({ '0:0': matrice }));
    const [envoyee] = ops.find((op) => op.op === 'cellules.ecrire')!.cellules;
    expect(envoyee).toMatchObject({ f: '=A2:A4*2', s: { b: true, mat: '3x1d' } });
    expect(depuisDb(envoyee)).toEqual(matrice);
    expect(ombre.ecarts(feuille, feuilleLue({ '0:0': { ...matrice } }))).toEqual([]);
    const { m: _m, s: _s, ...simple } = matrice;
    const [{ cellules }] = ombre.ecarts(feuille, feuilleLue({ '0:0': simple }));
    expect(cellules[0]).toMatchObject({ f: '=A2:A4*2', s: {} });
  });
});
