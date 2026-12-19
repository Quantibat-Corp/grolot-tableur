import { describe, expect, it } from 'vitest';
import {
  decritMiseEnForme,
  lireStyle,
  poserStyle,
  styleEgal,
  styleVoulu,
  type Style,
} from '../../lib/grolot/mise-en-forme';

const couleur = (rgb: number) => ({ getRgb: () => rgb });
const cote = (s: number, rgb = 0) => ({ s, c: couleur(rgb), isEmpty: () => s === 0 });

describe('lireStyle', () => {
  it('lit police, alignements, retrait et bordures', () => {
    const xf = {
      font: { fn: 'Arial', fs: 9, b: true, i: true, u: 3, s: true, c: couleur(0xc00000) },
      fill: { bg: () => couleur(0xd9e1f2), hasFill: () => true },
      align: { hor: 2, ver: 4, wrap: true, indent: 2 },
      border: { t: cote(7), b: cote(12, 0x1f4e78), l: cote(0), r: cote(6) },
    };
    expect(lireStyle(xf, '#,##0.00')).toEqual({
      b: true,
      i: true,
      u: true,
      st: true,
      color: 'C00000',
      fs: 9,
      fn: 'Arial',
      fill: 'D9E1F2',
      nf: '#,##0.00',
      ha: 'center',
      va: 'top',
      wrap: true,
      indent: 2,
      bd: { t: ['thin', '000000'], b: ['medium', '1F4E78'], r: ['dashed', '000000'] },
    });
  });

  it("n'écrit pas ce qui vaut le défaut de l'éditeur", () => {
    const xf = {
      font: { fn: 'Calibri', fs: 11, u: 2, c: couleur(0) },
      fill: { bg: () => couleur(0xffffff), hasFill: () => false },
      align: { hor: null, ver: 0, wrap: false, indent: 0 },
      border: { t: cote(0), b: cote(0) },
    };
    expect(lireStyle(xf, 'General')).toBeUndefined();
  });

  it('compare la police à celle du classeur', () => {
    const xf = { font: { fn: 'Arial', fs: 10 } };
    expect(lireStyle(xf, undefined, { fn: 'Arial', fs: 10 })).toBeUndefined();
    expect(lireStyle(xf, undefined, { fn: 'Calibri', fs: 11 })).toEqual({ fn: 'Arial', fs: 10 });
  });

  it('lit le double soulignement', () => {
    expect(lireStyle({ font: { u: 0 } }, undefined)).toEqual({ u: 'double' });
  });
});

describe('styleEgal', () => {
  it('compare les bordures côté par côté', () => {
    const a: Style = { b: true, bd: { t: ['thin', '000000'] } };
    expect(styleEgal(a, { b: true, bd: { t: ['thin', '000000'] } })).toBe(true);
    expect(styleEgal(a, { b: true, bd: { t: ['medium', '000000'] } })).toBe(false);
    expect(styleEgal(a, { b: true })).toBe(false);
    expect(styleEgal(undefined, {})).toBe(true);
  });
});

describe('styleVoulu', () => {
  const fichier: Style = { b: true, fn: 'Arial', bd: { b: ['thin', '000000'] } };

  it('prend le style enregistré quand la feuille décrit sa mise en forme', () => {
    expect(styleVoulu(fichier, { i: true }, true)).toEqual({ i: true });
    expect(styleVoulu(fichier, undefined, true)).toBeUndefined();
  });

  it('garde bordures et police du fichier tant que Grolot ne les décrit pas', () => {
    expect(styleVoulu(fichier, { i: true }, false)).toEqual({ fn: 'Arial', bd: { b: ['thin', '000000'] }, i: true });
    expect(styleVoulu({ b: true }, undefined, false)).toBeUndefined();
  });

  it('reconnaît une feuille qui décrit sa mise en forme fine', () => {
    expect(decritMiseEnForme([{ s: { b: true } }, { s: { nf: '0' } }])).toBe(false);
    expect(decritMiseEnForme([{ s: { bd: { t: ['thin', '000000'] } } }])).toBe(true);
    expect(decritMiseEnForme([{ n: 'À vérifier' }])).toBe(true);
    expect(decritMiseEnForme([{ h: 'https://exemple.fr' }])).toBe(true);
  });
});

/** Cellule du modèle : chaque appel des accesseurs est noté. */
function cellule() {
  const appels: [string, unknown][] = [];
  const noter =
    (nom: string) =>
    (valeur?: unknown): void => {
      appels.push([nom, valeur]);
    };
  const cell = { setStyle: noter('setStyle'), setBorder: noter('setBorder') };
  const modele: Record<string, any> = {
    bbox: { r1: 3, c1: 2 },
    worksheet: { _getCell: (_r: number, _c: number, fn: (cell: any) => void) => fn(cell) },
  };
  for (const nom of [
    'setFontname',
    'setFontsize',
    'setBold',
    'setItalic',
    'setUnderline',
    'setStrikeout',
    'setFontcolor',
    'setFillColor',
    'setAlignVertical',
    'setWrap',
    'setIndent',
  ])
    modele[nom] = noter(nom);
  const range = {
    range: modele,
    SetNumberFormat: noter('SetNumberFormat'),
    SetAlignHorizontal: noter('SetAlignHorizontal'),
  };
  class BorderProp {
    s = 0;
    c: unknown = null;
    setStyle(s: number) {
      this.s = s;
    }
  }
  class Border {
    initDefault() {}
  }
  const win = {
    Asc: { EUnderline: { underlineSingle: 3, underlineDouble: 0 } },
    AscCommonExcel: { createRgbColor: (r: number, g: number, b: number) => [r, g, b], Border, BorderProp },
  };
  return { appels, range, win };
}

describe('poserStyle', () => {
  it('remet le format au défaut puis pose chaque clé', () => {
    const { appels, range, win } = cellule();
    poserStyle(win, range, {
      fn: 'Arial',
      fs: 9,
      b: true,
      u: 'double',
      st: true,
      color: 'FF0000',
      fill: '00FF00',
      nf: '0.00',
      ha: 'right',
      va: 'center',
      wrap: true,
      indent: 1,
      bd: { l: ['thick', '0000FF'] },
    });
    expect(appels[0]).toEqual(['setStyle', null]);
    const noms = appels.map(([nom]) => nom);
    expect(noms).not.toContain('setItalic');
    expect(appels).toContainEqual(['setFontname', 'Arial']);
    expect(appels).toContainEqual(['setFontsize', 9]);
    expect(appels).toContainEqual(['setUnderline', 0]);
    expect(appels).toContainEqual(['setFontcolor', [255, 0, 0]]);
    expect(appels).toContainEqual(['setFillColor', [0, 255, 0]]);
    expect(appels).toContainEqual(['SetNumberFormat', '0.00']);
    expect(appels).toContainEqual(['SetAlignHorizontal', 'right']);
    expect(appels).toContainEqual(['setAlignVertical', 1]);
    expect(appels).toContainEqual(['setIndent', 1]);
    const bordure = appels.find(([nom]) => nom === 'setBorder')?.[1] as any;
    expect(bordure.l.s).toBe(13);
    expect(bordure.l.c).toEqual([0, 0, 255]);
    expect(bordure.t).toBeUndefined();
  });

  it('un style vide remet seulement le format au défaut', () => {
    const { appels, range, win } = cellule();
    poserStyle(win, range, {});
    expect(appels).toEqual([['setStyle', null]]);
  });
});
