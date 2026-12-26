import { describe, expect, it } from 'vitest';
import type { CelluleLue, FeuilleLue } from '../../lib/grolot/editeur';
import { celluleEgale, depuisDb, Ombre } from '../../lib/grolot/ombre';

function feuilleLue(cellules: Record<string, any>, extra: Partial<FeuilleLue> = {}): FeuilleLue {
  let lignes = 0;
  let colonnes = 0;
  for (const position of Object.keys(cellules)) {
    const [r, c] = position.split(':').map(Number);
    lignes = Math.max(lignes, r + 1);
    colonnes = Math.max(colonnes, c + 1);
  }
  return {
    id: 'ws-1',
    nom: 'DPGF',
    masquee: false,
    lignes,
    colonnes,
    hauteurs: new Map(),
    largeurs: new Map(),
    lignesMasquees: new Set(),
    colonnesMasquees: new Set(),
    cellules: new Map(Object.entries(cellules)),
    niveauxLignes: new Map(),
    niveauxColonnes: new Map(),
    fusions: [],
    volets: {},
    validations: [],
    sourcesValidations: [],
    ...extra,
  };
}

describe('Grolot shadow workbook', () => {
  it('creates a sheet with its rows, columns and cells', () => {
    const ombre = new Ombre();
    const { feuille, ops } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'N°' }, '1:1': { t: 'n', v: '12' } }), 0);
    expect(ops.map((op) => op.op)).toEqual(['feuille.creer', 'lignes.inserer', 'colonnes.inserer', 'cellules.ecrire']);
    expect(feuille.lignes).toHaveLength(2);
    expect(ombre.exporter(feuille).cellules).toHaveLength(2);
  });

  it('reports only changed and cleared cells', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '0:1': { t: 'n', v: '1' } }), 0);
    const ops = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'b' } }, { lignes: 1, colonnes: 2 }));
    expect(ops).toHaveLength(1);
    const ecritures = ops[0].cellules;
    expect(ecritures).toHaveLength(2);
    expect(ecritures.find((c: any) => c.c === feuille.colonnes[0]).v).toBe('b');
    expect(ecritures.find((c: any) => c.c === feuille.colonnes[1]).v).toBe('');
  });

  it('keeps cell identity across an inserted row', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '1:0': { t: 's', v: 'b' } }), 0);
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
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' }, '0:1': { t: 's', v: 'b' } }), 0);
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
      0,
    );
    const ops = ombre.ecarts(feuille, feuilleLue({ '0:0': { t: 's', v: 'a' } }, { lignes: 1, colonnes: 2 }));
    const [a, b] = ops[0].cellules;
    expect(a).toEqual({ l: feuille.lignes[0], c: feuille.colonnes[0], t: 's', v: 'a', s: {}, n: '', h: '' });
    expect(b).toEqual({ l: feuille.lignes[0], c: feuille.colonnes[1], t: 's', v: '', s: {} });
  });

  it('sends notes, links and the full style of a changed cell', () => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue({ '0:0': { t: 's', v: 'a' } }), 0);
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
    const { feuille, ops } = ombre.creer(lue, 0);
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
      0,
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
      0,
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
      0,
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
    const { feuille } = ombre.creer(lue, 0);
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
    const { feuille, ops } = ombre.creer(feuilleLue({ '0:0': matrice }), 0);
    const [envoyee] = ops.find((op) => op.op === 'cellules.ecrire')!.cellules;
    expect(envoyee).toMatchObject({ f: '=A2:A4*2', s: { b: true, mat: '3x1d' } });
    expect(depuisDb(envoyee)).toEqual(matrice);
    expect(ombre.ecarts(feuille, feuilleLue({ '0:0': { ...matrice } }))).toEqual([]);
    const { m: _m, s: _s, ...simple } = matrice;
    const [{ cellules }] = ombre.ecarts(feuille, feuilleLue({ '0:0': simple }));
    expect(cellules[0]).toMatchObject({ f: '=A2:A4*2', s: {} });
  });
});

describe('résultats recalculés', () => {
  const formule: CelluleLue = { t: 'n', v: '4', f: '=A1*2' };
  const debordee = (...valeurs: string[]) =>
    Object.fromEntries(
      valeurs.map((v, r) => [`${r}:0`, { t: 'n', v, f: '=SEQUENCE(B1)', ...(r ? {} : { m: `${valeurs.length}x1d` }) }]),
    );
  const ouvrir = (cellules: Record<string, any>, extra: Partial<FeuilleLue> = {}) => {
    const ombre = new Ombre();
    const lue = feuilleLue(cellules, extra);
    const { feuille } = ombre.creer(lue, 0);
    const place = ({ l, c, ...contenu }: any) => [feuille.lignes.indexOf(l), feuille.colonnes.indexOf(c), contenu];
    const envois = (suite: FeuilleLue, saisie = true) =>
      ombre.ecarts(feuille, suite, saisie).map((op) => [op.op, ...(op.cellules ?? []).map(place)]);
    return { ombre, feuille, envois, id: (r: number, c: number) => `${feuille.lignes[r]}|${feuille.colonnes[c]}` };
  };

  it('envoie le nouveau résultat d’une formule inchangée, une fois, hors des saisies', () => {
    const { envois } = ouvrir({ '0:0': { t: 'n', v: '2' }, '0:1': formule });
    const suite = feuilleLue({ '0:0': { t: 'n', v: '5' }, '0:1': { ...formule, v: '10' } });
    expect(envois(suite)).toEqual([
      ['cellules.ecrire', [0, 0, { t: 'n', v: '5' }]],
      ['cellules.resultats', [0, 1, { t: 'n', v: '10' }]],
    ]);
    expect(envois(suite)).toEqual([]);
    const erreur = feuilleLue({ '0:0': { t: 'n', v: '5' }, '0:1': { ...formule, t: 'e', v: '#N/A' } });
    expect(envois(erreur, false)).toEqual([['cellules.resultats', [0, 1, { t: 'e', v: '#N/A' }]]]);
  });

  it('ne tient pas pour nouveau un arrondi de calcul', () => {
    const { envois } = ouvrir({ '0:0': { ...formule, v: '0.3' }, '0:1': { ...formule, v: '1234567.89' } });
    const proche = { '0:0': { ...formule, v: '0.30000000000000004' }, '0:1': { ...formule, v: '1234567.8900000001' } };
    expect(envois(feuilleLue(proche))).toEqual([]);
    expect(envois(feuilleLue({ ...proche, '0:0': { ...formule, v: '0.301' } }))).toHaveLength(1);
  });

  it('garde de Grolot le résultat qu’il connaît, et rend celui de l’écran', () => {
    const { ombre, feuille, envois, id } = ouvrir({ '0:0': { t: 'n', v: '2' }, '0:1': formule });
    const ecran = feuilleLue({ '0:0': { t: 'n', v: '5' }, '0:1': { ...formule, v: '10' } });
    ombre.absorber(feuille, ecran, new Map([[id(0, 0), { t: 'n', v: '5' }]]));
    expect([...ombre.recalculees]).toEqual(['ws-1']);
    expect(envois(ecran, false)).toEqual([['cellules.resultats', [0, 1, { t: 'n', v: '10' }]]]);
    ombre.absorber(feuille, ecran, new Map([[id(0, 1), { ...formule, v: '10' }]]));
    expect([...ombre.recalculees]).toEqual([]);
    expect(envois(ecran)).toEqual([]);
  });

  it('rend les cases qu’une formule gagne ou perd quand Grolot change ce qu’elle lit', () => {
    const { ombre, feuille, envois } = ouvrir(debordee('1', '2'), { lignes: 3 });
    const suivre = (...valeurs: string[]) => {
      const ecran = feuilleLue(debordee(...valeurs), { lignes: 3 });
      ombre.absorber(feuille, ecran);
      return envois(ecran, false);
    };
    const f = '=SEQUENCE(B1)';
    expect(suivre('1', '2', '3')).toEqual([
      ['cellules.resultats', [0, 0, { t: 'n', v: '1', f, m: '3x1d' }], [2, 0, { t: 'n', v: '3', f, m: '' }]],
    ]);
    expect(suivre('1')).toEqual([
      [
        'cellules.resultats',
        [0, 0, { t: 'n', v: '1', f, m: '1x1d' }],
        [1, 0, { t: 's', v: '', f: '', m: '' }],
        [2, 0, { t: 's', v: '', f: '', m: '' }],
      ],
    ]);
    expect(suivre('1')).toEqual([]);
  });

  it('annonce les lignes neuves d’une formule qui déborde avec la saisie suivante', () => {
    const { ombre, feuille, envois } = ouvrir(debordee('1'));
    const ecran = feuilleLue(debordee('1', '2', '3'));
    ombre.absorber(feuille, ecran);
    expect(feuille.lignes).toHaveLength(1);
    expect(envois(ecran, false).map(([op, ...cellules]) => [op, cellules.length])).toEqual([['cellules.resultats', 1]]);
    expect(feuille.lignes).toHaveLength(1);
    const [lignes, saisies] = envois(feuilleLue({ ...debordee('1', '2', '3'), '2:1': { t: 's', v: 'Dépose' } }));
    expect([lignes[0], saisies[0], feuille.lignes.length]).toEqual(['lignes.inserer', 'colonnes.inserer', 3]);
  });

  it('partage un envoi que Grolot refuserait pour sa taille', () => {
    const { ombre, feuille } = ouvrir({ '0:0': { t: 'n', v: '0' } }, { lignes: 100_001 });
    const saisies = Object.fromEntries(Array.from({ length: 100_001 }, (_, r) => [`${r}:0`, { t: 'n', v: '1' }]));
    const envois = ombre.ecarts(feuille, feuilleLue(saisies)).map(({ op, cellules }) => [op, cellules.length]);
    expect(envois).toEqual([
      ['cellules.ecrire', 100_000],
      ['cellules.ecrire', 1],
    ]);
  }, 20_000);

  it('rend toute formule sur plusieurs cases que des lignes insérées par Grolot ont pu traverser', () => {
    const { ombre, feuille, envois } = ouvrir({ ...debordee('1', '2'), '0:1': formule });
    const ecran = feuilleLue({ ...debordee('1', '2'), '0:1': formule });
    ombre.absorber(feuille, ecran, new Map(), true);
    expect(envois(ecran, false)).toMatchObject([['cellules.resultats', [0, 0, { m: '2x1d' }], [1, 0, { m: '' }]]]);
  });
});
