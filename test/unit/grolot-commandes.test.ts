import { describe, expect, it } from 'vitest';
import { commandeDe } from '../../lib/grolot/commandes';
import { sousLePointeur } from '../../lib/grolot/poignee';

const touche = (
  key: string,
  mods: Partial<{ metaKey: boolean; ctrlKey: boolean; shiftKey: boolean; altKey: boolean }> = {},
) => ({
  key,
  metaKey: false,
  ctrlKey: false,
  shiftKey: false,
  altKey: false,
  ...mods,
});

describe('commandeDe', () => {
  it('Mac : Cmd+Maj+Z rétablit, Cmd+D et Cmd+R recopient, Cmd+Maj+V colle les valeurs', () => {
    expect(commandeDe(touche('Z', { metaKey: true, shiftKey: true }), true)).toBe('retablir');
    expect(commandeDe(touche('d', { metaKey: true }), true)).toBe('recopierBas');
    expect(commandeDe(touche('r', { metaKey: true }), true)).toBe('recopierDroite');
    expect(commandeDe(touche('V', { metaKey: true, shiftKey: true }), true)).toBe('collerValeurs');
  });

  it('Windows et Linux : la touche Ctrl', () => {
    expect(commandeDe(touche('z', { ctrlKey: true, shiftKey: true }), false)).toBe('retablir');
    expect(commandeDe(touche('d', { metaKey: true }), false)).toBeNull();
  });

  it('laisse au moteur les raccourcis qu’il connaît', () => {
    expect(commandeDe(touche('z', { metaKey: true }), true)).toBeNull();
    expect(commandeDe(touche('v', { metaKey: true }), true)).toBeNull();
    expect(commandeDe(touche('d', { metaKey: true, altKey: true }), true)).toBeNull();
    expect(commandeDe(touche('d', { metaKey: true, ctrlKey: true }), true)).toBeNull();
  });
});

describe('sousLePointeur', () => {
  it('retire l’arrondi à la moitié de la cellule et garde les autres arguments', () => {
    const recu: unknown[][] = [];
    const trouver = function (this: { nom: string }, ...args: unknown[]) {
      recu.push([this.nom, ...args]);
      return { row: 5 };
    };
    const vue = { nom: 'vue', trouver: sousLePointeur(trouver) };
    expect(vue.trouver(120, false, true)).toEqual({ row: 5 });
    expect(recu).toEqual([['vue', 120, false, false]]);
  });
});
