import { describe, expect, it, vi } from 'vitest';
import { ListeFonctions } from '../../lib/grolot/liste-fonctions';

function editeur() {
  const rappels: Array<(f: unknown[] | null) => void> = [];
  const show = vi.fn();
  const liste = { visible: false, show, hide: vi.fn(), isVisible: () => liste.visible };
  const win = {
    Asc: { editor: { asc_registerCallback: (_: string, f: (typeof rappels)[number]) => rappels.push(f) } },
    SSE: { getController: () => ({ getView: () => ({ funcMenu: liste }) }) },
  };
  return { win, liste, show, demander: (f: unknown[] | null) => rappels.forEach((r) => r(f)), rappels };
}

describe('Liste des fonctions', () => {
  it('ouvre la liste demandée en dernier, jamais celle que la frappe suivante a annulée', () => {
    const { win, liste, show, demander } = editeur();
    expect(new ListeFonctions().installer(win)).toBe(true);
    demander(['CAR']);
    demander(null);
    liste.show();
    expect(show).not.toHaveBeenCalled();
    demander(['SOMME']);
    liste.show();
    expect(show).toHaveBeenCalledTimes(1);
  });

  it('ferme aussitôt une liste ouverte devenue sans objet', () => {
    const { win, liste, demander } = editeur();
    new ListeFonctions().installer(win);
    liste.visible = true;
    demander(null);
    expect(liste.hide).toHaveBeenCalledTimes(1);
  });

  it('ne se pose qu’une fois par éditeur', () => {
    const { win, rappels } = editeur();
    new ListeFonctions().installer(win);
    new ListeFonctions().installer(win);
    expect(rappels).toHaveLength(1);
  });
});
