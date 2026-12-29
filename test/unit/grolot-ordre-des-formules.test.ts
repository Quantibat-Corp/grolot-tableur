import { describe, expect, it } from 'vitest';
import { feuilleVide, type FeuilleOmbre, type Ombre } from '../../lib/grolot/ombre';
import { pourLOrdreDeLEcran } from '../../lib/grolot/ordre-des-formules';

const suite = (prefixe: string, nombre: number) => Array.from({ length: nombre }, (_, rang) => `${prefixe}${rang + 1}`);

/** Déplacements que l'éditeur fait suivre à la formule, et de quelle feuille : « ws +2@3 » ajoute deux rangs en 3. */
type Avis = string;

/** Moteur réduit : chaque formule garde les déplacements qu'elle suit, dans l'ordre. */
function moteur() {
  class Range {
    constructor(
      public c1: number,
      public r1: number,
      public c2: number,
      public r2: number,
    ) {}
  }
  class CellBase {
    constructor(
      public row: number,
      public col: number,
    ) {}
  }
  class parserFormula {
    suivis: Avis[] = [];
    constructor(
      public texte: string,
      _parent: null,
      public ws: { id: string },
    ) {}
    parse = () => !this.texte.includes('ILLISIBLE');
    shiftCells(_avis: string, ws: string, plage: Range, pas: CellBase) {
      const [axe, debut, nombre] = pas.row ? ['l', plage.r1, pas.row] : ['c', plage.c1, pas.col];
      this.suivis.push(`${ws} ${axe}${nombre > 0 ? '+' : ''}${nombre}@${debut}`);
    }
    assemble = () =>
      [this.texte, ...(this.suivis.length ? [`[${this.ws.id} : ${this.suivis.join(', ')}]`] : [])].join('');
  }
  return {
    Asc: { Range, editor: { wbModel: { getWorksheetById: (id: string) => ({ id }) } } },
    AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 25, CellBase, c_oNotifyType: { Shift: 'shift' } },
    AscCommonExcel: { parserFormula, ParseResult: class {} },
  };
}

/** Écran d'une feuille « u » et d'une feuille « v ». */
const ecran = (lignes: string[], colonnes = suite('c', 4)): Ombre => {
  const feuilles: FeuilleOmbre[] = [
    { ...feuilleVide('u', 'ws-u', 'Un'), lignes, colonnes },
    { ...feuilleVide('v', 'ws-v', 'Deux'), lignes: suite('v', 3), colonnes: suite('w', 3) },
  ];
  return { feuilles, parId: (id: string) => feuilles.find((feuille) => feuille.id === id) } as unknown as Ombre;
};

/** `=X` écrite pour ces lignes et ces colonnes de « u », telle qu'elle se pose dans la feuille `ici`. */
const poser = (ombre: Ombre, lignes: string[], colonnes = suite('c', 4), formule = '=X', ici = 'ws-u') =>
  pourLOrdreDeLEcran(moteur(), ombre, [{ feuille: 'u', lignes, colonnes }])(formule, ici);

describe('formule écrite pour un autre ordre de lignes et de colonnes que celui de l’écran', () => {
  it('reste telle quelle quand l’ordre est le même, ou que la feuille n’est plus là', () => {
    expect(poser(ecran(suite('l', 6)), suite('l', 6))).toBe('=X');
    const ordres = [{ feuille: 'partie', lignes: ['a'], colonnes: ['b'] }];
    expect(pourLOrdreDeLEcran(moteur(), ecran(suite('l', 6)), ordres)('=X', 'ws-u')).toBe('=X');
    expect(pourLOrdreDeLEcran(moteur(), ecran(suite('l', 6)), [])('=X', 'ws-u')).toBe('=X');
  });

  it('perd les lignes retirées ici, de la dernière à la première, d’où qu’elle les lise', () => {
    const ombre = ecran(['l1', 'l4', 'l6']);
    expect(poser(ombre, suite('l', 6))).toBe('=X[ws-u : ws-u l-1@4, ws-u l-2@1]');
    expect(poser(ombre, suite('l', 6), undefined, '=X', 'ws-v')).toBe('=X[ws-v : ws-u l-1@4, ws-u l-2@1]');
  });

  it('gagne les lignes que celui qui l’a écrite ne connaît pas, sauf en bout de feuille', () => {
    expect(poser(ecran(['l1', 'n1', 'n2', 'l2', 'l3', 'n3']), suite('l', 3))).toBe('=X[ws-u : ws-u l+2@1]');
    // Retirées d'abord : les places d'arrivée se comptent sans elles.
    expect(poser(ecran(['n1', 'l2', 'l3']), suite('l', 3))).toBe('=X[ws-u : ws-u l-1@0, ws-u l+1@0]');
  });

  it('suit de même les colonnes', () => {
    expect(poser(ecran(suite('l', 3), ['c1', 'n', 'c3', 'c4']), suite('l', 3))).toBe(
      '=X[ws-u : ws-u c-1@1, ws-u c+1@1]',
    );
  });

  it('reste telle quelle quand l’éditeur ne sait pas la lire', () => {
    expect(poser(ecran(['l1', 'l3']), suite('l', 3), undefined, '=ILLISIBLE(')).toBe('=ILLISIBLE(');
  });
});
