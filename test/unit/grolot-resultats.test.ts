import { describe, expect, it } from 'vitest';
import type { CelluleLue, FeuilleLue } from '../../lib/grolot/editeur';
import { Ombre } from '../../lib/grolot/ombre';
import { Reecriture } from '../../lib/grolot/references';
import { feuilleLue } from './feuille-lue';

describe('résultats recalculés', () => {
  const formule: CelluleLue = { t: 'n', v: '4', f: '=A1*2' };
  const debordee = (...valeurs: string[]) =>
    Object.fromEntries(
      valeurs.map((v, r) => [`${r}:0`, { t: 'n', v, f: '=SEQUENCE(B1)', ...(r ? {} : { m: `${valeurs.length}x1d` }) }]),
    );
  const ouvrir = (cellules: Record<string, any>, extra: Partial<FeuilleLue> = {}) => {
    const ombre = new Ombre();
    const lue = feuilleLue(cellules, extra);
    const { feuille } = ombre.creer(lue);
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

  it('distingue un résultat nul d’une formule pas encore calculée', () => {
    const { envois } = ouvrir({ '0:0': { ...formule, v: '' }, '0:1': { t: 'n', v: '' } });
    const ecran = feuilleLue({ '0:0': { ...formule, v: '0' }, '0:1': { t: 'n', v: '0' } });
    expect(envois(ecran)).toEqual([
      ['cellules.ecrire', [0, 1, { t: 'n', v: '0' }]],
      ['cellules.resultats', [0, 0, { t: 'n', v: '0' }]],
    ]);
  });

  it('garde la mise en forme d’une case dont le contenu reste à rendre', () => {
    const { ombre, feuille, envois } = ouvrir({
      ...debordee('1', '2'),
      '2:0': { t: 's', v: '', s: { g: 1 }, n: 'note' },
    });
    const ecran = feuilleLue({ ...debordee('1', '2', '3') });
    ecran.cellules.set('2:0', { ...ecran.cellules.get('2:0')!, s: { g: 1 }, n: 'note' } as CelluleLue);
    for (const deplacee of [false, true]) {
      ombre.absorber(feuille, ecran, new Map(), deplacee);
      expect(feuille.cellules.get([...feuille.cellules.keys()].at(-1)!)).toMatchObject({ s: { g: 1 }, n: 'note' });
    }
    // Une saisie ailleurs dans la feuille ne fait pas de ce résultat une saisie.
    expect(envois(ecran).map(([op, ...cellules]) => [op, cellules.length])).toEqual([['cellules.resultats', 3]]);
    expect(envois(ecran)).toEqual([]);
  });

  it('ne présente pas comme une saisie les cases qu’une formule gagne ou perd pendant qu’on tape', () => {
    const { envois } = ouvrir({ ...debordee('1', '2'), '0:1': { t: 'n', v: '2' }, '3:1': { t: 's', v: 'fin' } });
    const taper = (nombre: string, ...valeurs: string[]) =>
      envois(feuilleLue({ ...debordee(...valeurs), '0:1': { t: 'n', v: nombre }, '3:1': { t: 's', v: 'fin' } }));
    const f = '=SEQUENCE(B1)';
    expect(taper('3', '1', '2', '3')).toEqual([
      ['cellules.ecrire', [0, 1, { t: 'n', v: '3' }]],
      ['cellules.resultats', [0, 0, { t: 'n', v: '1', f, m: '3x1d' }], [2, 0, { t: 'n', v: '3', f, m: '' }]],
    ]);
    expect(taper('1', '1')).toEqual([
      ['cellules.ecrire', [0, 1, { t: 'n', v: '1' }]],
      [
        'cellules.resultats',
        [0, 0, { t: 'n', v: '1', f, m: '1x1d' }],
        [1, 0, { t: 's', v: '', f: '', m: '' }],
        [2, 0, { t: 's', v: '', f: '', m: '' }],
      ],
    ]);
  });

  it('envoie comme saisies ce qu’on tape dans l’étendue, une étendue fixe récrite et une formule remplacée', () => {
    const { envois } = ouvrir(debordee('1', '2', '3'));
    const tapee = envois(feuilleLue({ ...debordee('1'), '1:0': { t: 's', v: 'à moi' } }, { lignes: 3 }));
    expect(tapee).toMatchObject([
      ['cellules.ecrire', [1, 0, { v: 'à moi' }]],
      ['cellules.resultats', [0, 0, { m: '1x1d' }], [2, 0, { v: '', f: '' }]],
    ]);
    const autre = ouvrir(debordee('1', '2'));
    expect(autre.envois(feuilleLue({ '0:0': { t: 'n', v: '7' } }, { lignes: 2 })).map(([op]) => op)).toEqual([
      'cellules.ecrire',
    ]);
    const fixe = (nombre: number) =>
      Object.fromEntries(
        Array.from({ length: nombre }, (_, r) => [
          `${r}:0`,
          { t: 'n', v: '1', f: '=B1:B9', ...(r ? {} : { m: `${nombre}x1` }) },
        ]),
      );
    const recrite = ouvrir(fixe(2), { lignes: 3 });
    expect(recrite.envois(feuilleLue(fixe(3))).map(([op, ...cellules]) => [op, cellules.length])).toEqual([
      ['cellules.ecrire', 2],
    ]);
  });

  it('envoie à part la mise en forme changée en même temps que l’étendue', () => {
    const { envois } = ouvrir({ ...debordee('1'), '1:0': { t: 's', v: '' } });
    const ecran = feuilleLue(debordee('1', '2'));
    ecran.cellules.set('1:0', { ...ecran.cellules.get('1:0')!, s: { g: 1 } } as CelluleLue);
    expect(envois(ecran)).toEqual([
      ['cellules.ecrire', [1, 0, { t: 's', v: '', s: { g: 1 }, r: 'contenu' }]],
      [
        'cellules.resultats',
        [0, 0, { t: 'n', v: '1', f: '=SEQUENCE(B1)', m: '2x1d' }],
        [1, 0, { t: 'n', v: '2', f: '=SEQUENCE(B1)', m: '' }],
      ],
    ]);
    expect(envois(ecran)).toEqual([]);
  });

  it('fait vider les cases d’une formule que Grolot vient de remplacer', () => {
    const { ombre, feuille, envois, id } = ouvrir(debordee('1', '2', '3'));
    const ecran = feuilleLue({ '0:0': { t: 'n', v: '7' } }, { lignes: 3 });
    ombre.absorber(feuille, ecran, new Map([[id(0, 0), { t: 'n', v: '7' }]]));
    expect(envois(ecran, false)).toEqual([
      ['cellules.resultats', [1, 0, { t: 's', v: '', f: '', m: '' }], [2, 0, { t: 's', v: '', f: '', m: '' }]],
    ]);
  });

  it('ne vide que les cases de cette formule', () => {
    const autre: CelluleLue = { t: 'n', v: '5', f: '=A1+1' };
    const { ombre, feuille, envois } = ouvrir({ ...debordee('1', '2'), '0:1': autre, '1:1': { t: 's', v: 'x' } });
    // `autre` et le texte ont disparu de l'écran sans que Grolot n'écrive : la prochaine saisie les dira.
    const ecran = feuilleLue(debordee('1'), { lignes: 2, colonnes: 2 });
    ombre.absorber(feuille, ecran);
    expect(envois(ecran, false)).toEqual([
      [
        'cellules.resultats',
        [0, 0, { t: 'n', v: '1', f: '=SEQUENCE(B1)', m: '1x1d' }],
        [1, 0, { t: 's', v: '', f: '', m: '' }],
      ],
    ]);
  });

  describe('formule que l’éditeur ne sait pas calculer ici', () => {
    const inconnue: CelluleLue = { t: 'n', v: '12', f: '=INDIRECT("Menu!A1")' };
    const erreur = (v: string) => feuilleLue({ '0:0': { ...inconnue, t: 'e', v } });
    it.each([
      ['#NAME?', false, []],
      ['#NAME?', true, []],
      ['#REF!', true, []],
      ['#REF!', false, ['cellules.resultats']],
      ['#DIV/0!', true, ['cellules.resultats']],
    ])('%s, sans le fichier d’origine : %s', (v, sansFichier, attendu) => {
      const { ombre, feuille, envois } = ouvrir({ '0:0': inconnue });
      ombre.sansFichier = sansFichier;
      ombre.absorber(feuille, erreur(v));
      expect(ombre.recalculees.size).toBe(attendu.length);
      expect(envois(erreur(v)).map(([op]) => op)).toEqual(attendu);
      // Recalculée ensuite : son résultat part.
      expect(envois(feuilleLue({ '0:0': { ...inconnue, v: '13' } }))).toHaveLength(1);
    });

    it('rend l’erreur d’une formule que Grolot n’avait pas calculée', () => {
      const { ombre, feuille, envois } = ouvrir({ '0:0': { ...inconnue, v: '' } });
      ombre.absorber(feuille, erreur('#NAME?'));
      expect(envois(erreur('#NAME?'))).toEqual([['cellules.resultats', [0, 0, { t: 'e', v: '#NAME?' }]]]);
    });

    it('rend l’erreur quand Grolot en a une autre, ou n’a qu’une valeur', () => {
      for (const connue of [
        { ...inconnue, t: 'e', v: '#N/A' },
        { t: 'n', v: '12' },
      ] as CelluleLue[]) {
        const { ombre, feuille, envois } = ouvrir({ '0:0': connue });
        ombre.absorber(feuille, erreur('#NAME?'));
        expect(envois(erreur('#NAME?'), false)).toMatchObject([['cellules.resultats', [0, 0, { v: '#NAME?' }]]]);
      }
    });

    describe('garde le résultat de Grolot quand l’utilisateur ne change pas la formule', () => {
      const montree = { ...inconnue, t: 'e', v: '#NAME?' } as CelluleLue;
      const tenir = (cellules: Record<string, CelluleLue> = { '0:0': inconnue }) => {
        const classeur = ouvrir(cellules, { lignes: 3 });
        const ecran = Object.fromEntries(Object.entries(cellules).map(([place, c]) => [place, { ...montree, f: c.f }]));
        classeur.ombre.absorber(classeur.feuille, feuilleLue(ecran, { lignes: 3 }));
        return classeur;
      };
      const saisie = (cellules: Record<string, CelluleLue>) => feuilleLue(cellules, { lignes: 3 });

      it('mise en gras, puis remise en maigre', () => {
        const { envois } = tenir();
        const gras = { ...montree, s: { b: true } } as CelluleLue;
        expect(envois(saisie({ '0:0': gras }))).toMatchObject([
          ['cellules.ecrire', [0, 0, { t: 'n', v: '12', s: { b: true } }]],
        ]);
        expect(envois(saisie({ '0:0': montree }))).toMatchObject([
          ['cellules.ecrire', [0, 0, { t: 'n', v: '12', s: {} }]],
        ]);
      });

      it('après une autre écriture de Grolot, et la mise en forme reprise du fichier', () => {
        const { ombre, feuille, envois } = tenir();
        ombre.absorber(feuille, saisie({ '0:0': montree }));
        expect(ombre.recalculees.size).toBe(0);
        const gras = { ...montree, s: { b: true } } as CelluleLue;
        expect(envois(saisie({ '0:0': gras }))).toMatchObject([['cellules.ecrire', [0, 0, { t: 'n', v: '12' }]]]);
      });

      it('formule réécrite par une ligne insérée, pas par l’utilisateur', () => {
        const lit = (r: number): CelluleLue => ({ ...inconnue, f: `=INCONNUE(Menu!A${r},"A1")` });
        const reecrite = { ...montree, f: '=INCONNUE(Menu!A2,"A1")' } as CelluleLue;
        for (const [reecrites, attendu] of [
          [true, { t: 'n', v: '12' }],
          [false, { t: 'e', v: '#NAME?' }],
        ] as const) {
          const { ombre, envois } = tenir({ '0:0': lit(1) });
          const menu = { id: 'menu', wsId: 'ws-menu', nom: 'Menu' };
          const inseree = { type: 'lignes+', ws: 'ws-menu', position: 0, nombre: 1 } as const;
          ombre.reecriture = reecrites ? new Reecriture([menu], [inseree]) : null;
          expect(envois(saisie({ '0:0': reecrite }))).toMatchObject([['cellules.ecrire', [0, 0, attendu]]]);
        }
      });

      it('sauf si une autre formule la remplace, ou si elle se calcule', () => {
        const autre = { ...montree, f: '=AUTRE(1)' } as CelluleLue;
        const { ombre, envois } = tenir();
        ombre.reecriture = new Reecriture([], []);
        expect(envois(saisie({ '0:0': autre }))).toMatchObject([['cellules.ecrire', [0, 0, { t: 'e', v: '#NAME?' }]]]);
        const calculee = tenir();
        expect(calculee.envois(saisie({ '0:0': { ...inconnue, v: '13' } }))).toMatchObject([
          ['cellules.resultats', [0, 0, { t: 'n', v: '13' }]],
        ]);
        const gras = { ...montree, s: { b: true } } as CelluleLue;
        expect(calculee.envois(saisie({ '0:0': gras }))).toMatchObject([['cellules.ecrire', [0, 0, { t: 'e' }]]]);
      });
    });

    it('laisse en place les cases que cette formule remplissait', () => {
      const { ombre, feuille, envois } = ouvrir(debordee('1', '2'));
      const ecran = feuilleLue({ '0:0': { t: 'e', v: '#NAME?', f: '=SEQUENCE(B1)', m: '1x1d' } }, { lignes: 2 });
      ombre.absorber(feuille, ecran);
      expect(envois(ecran)).toEqual([]);
    });
  });
});
