import { describe, expect, it } from 'vitest';
import { feuilleDecrite, type InstantaneFeuille } from '../../lib/grolot/alignement';
import type { FeuilleLue } from '../../lib/grolot/editeur';
import { memesValidations, Ombre } from '../../lib/grolot/ombre';
import {
  bornerValidations,
  canoniques,
  etendueValidations,
  lireValidations,
  memesValidationsLues,
  poserValidations,
  sourceListe,
  type ValidationLue,
} from '../../lib/grolot/validations';

const STATUTS = ['Non commencé', 'En cours', 'À vérifier', 'Validé, relu', 'L’entreprise « Dupont »', 'Bloqué'];
const MAX = { lignes: 1048576, colonnes: 16384 };
const v = (r1: number, c1: number, r2: number, c2: number, valeurs = STATUTS): ValidationLue => ({
  r1,
  c1,
  r2,
  c2,
  valeurs,
});

describe('forme canonique des listes de validation', () => {
  it('une plage ou deux plages jointives, dans un autre ordre : même sens', () => {
    expect(memesValidationsLues([v(4, 13, 39, 13)], [v(20, 13, 39, 13), v(4, 13, 19, 13)])).toBe(true);
    expect(canoniques([v(20, 13, 39, 13), v(4, 13, 19, 13)])).toEqual([v(4, 13, 39, 13)]);
  });

  it('deux colonnes voisines et la même liste : un seul rectangle ; un trou reste un trou', () => {
    expect(canoniques([v(1, 2, 3, 2), v(1, 3, 3, 3)])).toEqual([v(1, 2, 3, 3)]);
    expect(canoniques([v(1, 2, 3, 2), v(5, 2, 6, 2)])).toEqual([v(1, 2, 3, 2), v(5, 2, 6, 2)]);
  });

  it('des plages qui se chevauchent comptent une fois', () => {
    expect(canoniques([v(1, 1, 5, 1), v(3, 1, 8, 1)])).toEqual([v(1, 1, 8, 1)]);
  });

  it('d’autres valeurs, ou les mêmes dans un autre ordre, changent le sens', () => {
    expect(memesValidationsLues([v(1, 1, 3, 1)], [v(1, 1, 3, 1, [...STATUTS].reverse())])).toBe(false);
    expect(memesValidationsLues([v(1, 1, 3, 1)], [v(1, 1, 4, 1)])).toBe(false);
    expect(memesValidationsLues([v(1, 1, 3, 1)], [])).toBe(false);
  });
});

describe('source de la liste', () => {
  it('liste en ligne comme Excel, accents, apostrophes typographiques et guillemets compris', () => {
    expect(sourceListe(['Non commencé', 'L’annexe', 'Dit "B"'])).toBe('"Non commencé,L’annexe,Dit ""B"""');
  });

  it('tableau de constantes quand une valeur contient une virgule', () => {
    expect(sourceListe(['Validé, relu', 'Bloqué'])).toBe('{"Validé, relu","Bloqué"}');
  });

  it('tableau de constantes au-delà de 255 caractères en ligne', () => {
    const longues = Array.from({ length: 30 }, (_, i) => `Valeur numéro ${i}`);
    expect(sourceListe(longues).startsWith('{"Valeur numéro 0",')).toBe(true);
  });
});

describe('étendue', () => {
  it('une liste posée jusqu’au bout de la feuille s’arrête à son étendue et ne l’étend pas', () => {
    const colonne = v(1, 13, MAX.lignes - 1, 13);
    expect(etendueValidations([colonne, v(1, 2, 40, 2)], MAX)).toEqual({ ligne: 40, colonne: 13 });
    expect(bornerValidations([colonne], 41, 14, MAX)).toEqual([v(1, 13, 40, 13)]);
    expect(bornerValidations([v(50, 1, MAX.lignes - 1, 1)], 41, 14, MAX)).toEqual([]);
  });
});

type Dv = { Id: number; type: number; ranges: any[]; formula1?: any; valeurs?: string[]; showErrorMessage?: boolean };

/** Fenêtre et feuille factices : une validation lit ses valeurs comme l'éditeur, depuis sa source. */
function editeur(elems: Dv[] = []) {
  const journal: string[] = [];
  let id = 100;
  const valeursDe = (texte: string): string[] => {
    if (texte.startsWith('{'))
      return [...texte.slice(1, -1).matchAll(/"((?:[^"]|"")*)"/g)].map((m) => m[1].replace(/""/g, '"'));
    return texte.slice(1, -1).replace(/""/g, '"').split(',');
  };
  for (const dv of elems) Object.assign(dv, { _getListValues: () => [dv.valeurs] });
  const ws: any = {
    dataValidations: {
      elems,
      delete(_ws: any, idDv: number, historique: boolean) {
        journal.push(`delete ${idDv} ${historique}`);
        elems.splice(
          elems.findIndex((e) => e.Id === idDv),
          1,
        );
      },
    },
    addDataValidation(dv: any, historique: boolean) {
      journal.push(`add ${dv.formula1.text} ${historique}`);
      dv._getListValues = () => [valeursDe(dv.formula1.text)];
      elems.push(dv);
    },
  };
  const win = {
    AscCommon: { gc_nMaxRow: MAX.lignes, gc_nMaxCol: MAX.colonnes },
    Asc: {
      EDataValidationType: { List: 4, Whole: 7 },
      Range: class {
        constructor(
          public c1: number,
          public r1: number,
          public c2: number,
          public r2: number,
        ) {}
      },
      CDataFormula: class {
        constructor(public text: string) {}
      },
    },
    AscCommonExcel: {
      CDataValidation: class {
        Id = ++id;
      },
    },
  };
  return { ws, win, journal, elems };
}

describe('lecture et pose dans l’éditeur', () => {
  it('lit les listes seules, une entrée par plage', () => {
    const { ws, win } = editeur([
      {
        Id: 1,
        type: 4,
        ranges: [
          { r1: 1, c1: 2, r2: 3, c2: 2 },
          { r1: 6, c1: 2, r2: 6, c2: 2 },
        ],
        valeurs: STATUTS,
      },
      { Id: 2, type: 7, ranges: [{ r1: 1, c1: 5, r2: 3, c2: 5 }], valeurs: ['1'] },
    ]);
    expect(lireValidations(win, ws)).toEqual([v(1, 2, 3, 2), v(6, 2, 6, 2)]);
  });

  it('sans effet quand le sens est déjà le bon', () => {
    const { ws, win, journal } = editeur([
      { Id: 1, type: 4, ranges: [{ r1: 4, c1: 13, r2: 19, c2: 13 }], valeurs: STATUTS },
      { Id: 2, type: 4, ranges: [{ r1: 20, c1: 13, r2: 39, c2: 13 }], valeurs: STATUTS },
    ]);
    poserValidations(win, ws, [v(4, 13, 39, 13)]);
    expect(journal).toEqual([]);
  });

  it('remplace les listes, garde les autres validations, sans message bloquant et avec la flèche', () => {
    const { ws, win, journal, elems } = editeur([
      { Id: 1, type: 4, ranges: [{ r1: 4, c1: 13, r2: 39, c2: 13 }], valeurs: ['Ancienne'] },
      { Id: 2, type: 7, ranges: [{ r1: 1, c1: 5, r2: 3, c2: 5 }], valeurs: ['1'] },
    ]);
    poserValidations(win, ws, [v(4, 13, 39, 13), v(4, 14, 39, 14, ['Lot 1', 'Lot 2'])]);
    expect(journal).toEqual([
      'delete 1 true',
      'add {"Non commencé","En cours","À vérifier","Validé, relu","L’entreprise « Dupont »","Bloqué"} true',
      'add "Lot 1,Lot 2" true',
    ]);
    expect(elems.map((e) => e.Id)).toEqual([2, expect.any(Number), expect.any(Number)]);
    const posee: any = elems[1];
    expect([posee.type, posee.showDropDown, posee.showErrorMessage, posee.allowBlank]).toEqual([4, false, false, true]);
    expect(lireValidations(win, ws)).toEqual([v(4, 13, 39, 13), v(4, 14, 39, 14, ['Lot 1', 'Lot 2'])]);
  });
});

function feuilleLue(validations: ValidationLue[]): FeuilleLue {
  return {
    id: 'ws-1',
    nom: 'Métré',
    masquee: false,
    lignes: 4,
    colonnes: 3,
    hauteurs: new Map(),
    largeurs: new Map(),
    lignesMasquees: new Set(),
    lignesFiltrees: new Set(),
    colonnesMasquees: new Set(),
    cellules: new Map([['3:2', { t: 's', v: 'x' }]]),
    niveauxLignes: new Map(),
    niveauxColonnes: new Map(),
    fusions: [],
    volets: {},
    validations: canoniques(validations),
    sourcesValidations: [],
  };
}

describe('validations dans la copie de Grolot', () => {
  const lier = (validations: ValidationLue[]) => {
    const ombre = new Ombre();
    const { feuille } = ombre.creer(feuilleLue(validations));
    return { ombre, feuille };
  };

  it('envoyées en identifiants à la création, comme les fusions', () => {
    const ombre = new Ombre();
    const { feuille, ops } = ombre.creer(feuilleLue([v(1, 2, 3, 2)]));
    const modif = ops.find((op) => op.op === 'feuille.modifier');
    expect(modif?.validations).toEqual([
      {
        l1: feuille.lignes[1],
        c1: feuille.colonnes[2],
        l2: feuille.lignes[3],
        c2: feuille.colonnes[2],
        valeurs: STATUTS,
      },
    ]);
    expect(ombre.exporter(feuille).validations).toEqual(modif?.validations);
  });

  it('une liste qui garde son sens ne repart pas ; une liste changée repart seule', () => {
    const { ombre, feuille } = lier([v(1, 2, 3, 2)]);
    expect(ombre.ecarts(feuille, feuilleLue([v(2, 2, 3, 2), v(1, 2, 1, 2)]))).toEqual([]);
    const ops = ombre.ecarts(feuille, feuilleLue([v(1, 2, 3, 2, ['Oui', 'Non, pas encore'])]));
    expect(ops).toEqual([
      {
        op: 'feuille.modifier',
        feuille: feuille.id,
        validations: [
          {
            l1: feuille.lignes[1],
            c1: feuille.colonnes[2],
            l2: feuille.lignes[3],
            c2: feuille.colonnes[2],
            valeurs: ['Oui', 'Non, pas encore'],
          },
        ],
      },
    ]);
    expect(ombre.ecarts(feuille, feuilleLue([]))).toEqual([
      { op: 'feuille.modifier', feuille: feuille.id, validations: [] },
    ]);
  });

  it('comparées dans n’importe quel ordre', () => {
    const a = { l1: 'l1', c1: 'c1', l2: 'l2', c2: 'c1', valeurs: ['A'] };
    const b = { l1: 'l1', c1: 'c2', l2: 'l2', c2: 'c2', valeurs: ['B'] };
    expect(memesValidations([a, b], [b, a])).toBe(true);
    expect(memesValidations([a], [{ ...a, valeurs: ['A', 'B'] }])).toBe(false);
  });

  it('une borne supprimée retire la liste, comme une fusion', () => {
    const { ombre, feuille } = lier([v(1, 2, 3, 2)]);
    const ops: any[] = [];
    ombre.structure({ type: 'lignes-', ws: 'ws-1', debut: 3, fin: 3 }, ops);
    expect(feuille.validations).toEqual([]);
  });

  it('les listes de Grolot en positions de l’éditeur ; une borne inconnue est ignorée', () => {
    const { ombre, feuille } = lier([]);
    const [l1, , , l4] = feuille.lignes;
    expect(
      ombre.plagesValidations(feuille, [
        { l1, c1: feuille.colonnes[2], l2: l4, c2: feuille.colonnes[2], valeurs: STATUTS },
        { l1: 'inconnue', c1: feuille.colonnes[2], l2: l4, c2: feuille.colonnes[2], valeurs: ['x'] },
      ]),
    ).toEqual([v(0, 2, 3, 2)]);
  });

  it('une feuille enregistrée qui porte des listes décrit sa disposition', () => {
    const db: InstantaneFeuille = {
      id: 'f',
      nom: 'Métré',
      position: 0,
      masquee: false,
      lignes: [],
      colonnes: [],
      cellules: [],
    };
    expect(feuilleDecrite(db)).toBe(false);
    expect(feuilleDecrite({ ...db, validations: [{ l1: 'l1', c1: 'c1', l2: 'l2', c2: 'c1', valeurs: ['A'] }] })).toBe(
      true,
    );
  });

  it('listes du fichier inconnues de Grolot : la copie reprend celles de Grolot, l’écart part au prochain envoi', () => {
    const { ombre, feuille } = lier([v(1, 2, 3, 2)]);
    const [, l2, l3, l4] = feuille.lignes;
    const c3 = feuille.colonnes[2];
    // Grolot connaît la même liste en deux morceaux : même sens, rien ne part.
    ombre.reprendreMiseEnForme(feuille, {
      cellules: [],
      lignes: feuille.lignes.map((id) => ({ id })),
      colonnes: feuille.colonnes.map((id) => ({ id })),
      validations: [
        { l1: l3, c1: c3, l2: l4, c2: c3, valeurs: STATUTS },
        { l1: l2, c1: c3, l2: l2, c2: c3, valeurs: STATUTS },
      ],
    });
    expect(ombre.ecarts(feuille, feuilleLue([v(1, 2, 3, 2)])).filter((op) => 'validations' in op)).toEqual([]);
    // Grolot n'en connaît aucune : celle du fichier part.
    ombre.reprendreMiseEnForme(feuille, {
      cellules: [],
      lignes: feuille.lignes.map((id) => ({ id })),
      colonnes: feuille.colonnes.map((id) => ({ id })),
    });
    expect(ombre.ecarts(feuille, feuilleLue([v(1, 2, 3, 2)])).filter((op) => 'validations' in op)).toHaveLength(1);
  });
});
