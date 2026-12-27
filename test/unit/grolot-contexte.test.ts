import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  DELAI_CONTEXTE,
  DemandesContexte,
  identifiants,
  intervalles,
  lireEntrees,
  type Contexte,
} from '../../lib/grolot/contexte';
import { MenuContextuel } from '../../lib/grolot/menu-contextuel';

afterEach(() => {
  vi.useRealTimers();
});

describe('identifiants de la sélection', () => {
  const lignes = ['l1', 'l2', 'l3', 'l4'];

  it('dans l’ordre, sans doublon, plusieurs plages comprises', () => {
    expect(
      identifiants(lignes, [
        { debut: 1, fin: 2 },
        { debut: 2, fin: 3 },
        { debut: 0, fin: 0 },
      ]),
    ).toEqual(['l2', 'l3', 'l4', 'l1']);
  });

  it('une colonne entière s’arrête à la fin de la feuille ; au-delà, une position inconnue', () => {
    expect(identifiants(lignes, [{ debut: 2, fin: 1048575 }])).toEqual(['l3', 'l4']);
    expect(identifiants(lignes, [{ debut: 6, fin: 9 }])).toEqual([null]);
    expect(identifiants([], [{ debut: 0, fin: 0 }])).toEqual([null]);
  });
});

describe('intervalles des positions', () => {
  it('réunit les positions qui se suivent, dans l’ordre, sans doublon', () => {
    expect(intervalles([7, 1, 2, 3, 2, 9, 8])).toEqual([
      { debut: 1, fin: 3 },
      { debut: 7, fin: 9 },
    ]);
    expect(intervalles([4])).toEqual([{ debut: 4, fin: 4 }]);
    expect(intervalles([])).toEqual([]);
  });
});

describe('entrées de l’hôte', () => {
  it('garde les entrées bien formées, sous-menus compris, et range les séparateurs', () => {
    expect(
      lireEntrees([
        { separator: true },
        { id: 'a', label: 'Ouvrir dans le repérage' },
        { separator: true },
        { separator: true },
        { id: 'b', label: 'Corriger les plans…', disabled: true },
        { id: 'c', label: 'Ajouter une note', children: [{ id: 'c1', label: 'Note générale' }, { label: 'x' }] },
        { id: 'd', label: 'Vide', children: [] },
        { id: 5, label: 'mauvais' },
        { separator: true },
      ]),
    ).toEqual([
      { id: 'a', label: 'Ouvrir dans le repérage', disabled: false, checked: false, children: null },
      { separator: true },
      { id: 'b', label: 'Corriger les plans…', disabled: true, checked: false, children: null },
      {
        id: 'c',
        label: 'Ajouter une note',
        disabled: false,
        checked: false,
        children: [{ id: 'c1', label: 'Note générale', disabled: false, checked: false, children: null }],
      },
    ]);
    expect(lireEntrees(null)).toEqual([]);
  });

  it('garde la coche d’une entrée, sous-menus compris ; faux par défaut et pour tout ce qui n’est pas true', () => {
    expect(
      lireEntrees([
        {
          id: 'lot',
          label: 'Lot',
          children: [
            { id: 'lot-02', label: '02 Gros œuvre', checked: true },
            { id: 'lot-03', label: '03 Charpente', checked: 'true' },
            { id: 'lot-04', label: '04 Couverture' },
          ],
        },
        { id: 'vue', label: 'Afficher les notas', checked: true, disabled: true },
      ]),
    ).toEqual([
      {
        id: 'lot',
        label: 'Lot',
        disabled: false,
        checked: false,
        children: [
          { id: 'lot-02', label: '02 Gros œuvre', disabled: false, checked: true, children: null },
          { id: 'lot-03', label: '03 Charpente', disabled: false, checked: false, children: null },
          { id: 'lot-04', label: '04 Couverture', disabled: false, checked: false, children: null },
        ],
      },
      { id: 'vue', label: 'Afficher les notas', disabled: true, checked: true, children: null },
    ]);
  });
});

describe('demandes à l’hôte', () => {
  const contexte: Contexte = { feuille: 'metre', lignes: ['l3'], colonnes: ['c2'] };

  it('envoie sheet:context et rend la réponse de la même demande', async () => {
    const envoyer = vi.fn();
    const demandes = new DemandesContexte(envoyer);
    const attente = demandes.demander(contexte);
    expect(envoyer).toHaveBeenCalledWith('sheet:context', { requestId: 'ctx-1', ...contexte });
    expect(demandes.repondre({ requestId: 'ctx-9', items: [] })).toBe(false);
    expect(demandes.repondre({ requestId: 'ctx-1', items: [{ id: 'a', label: 'A' }] })).toBe(true);
    await expect(attente).resolves.toEqual([{ id: 'a', label: 'A', disabled: false, checked: false, children: null }]);
  });

  it('sans réponse en 300 ms : liste vide ; une réponse tardive est ignorée', async () => {
    vi.useFakeTimers();
    const demandes = new DemandesContexte(vi.fn());
    const attente = demandes.demander(contexte);
    let resolue = false;
    void attente.then(() => (resolue = true));
    await vi.advanceTimersByTimeAsync(DELAI_CONTEXTE - 1);
    expect(resolue).toBe(false);
    await vi.advanceTimersByTimeAsync(1);
    await expect(attente).resolves.toEqual([]);
    expect(demandes.repondre({ requestId: 'ctx-1', items: [{ id: 'a', label: 'A' }] })).toBe(false);
  });
});

/** Menus, contrôleur et barre des onglets factices, construits comme ceux de l'éditeur. */
function editeur() {
  class MenuItem {
    caption: string;
    value: unknown;
    menu: unknown;
    disabled: boolean;
    checkable: boolean;
    checked: boolean;
    ecouteurs: Record<string, ((item: MenuItem) => void)[]> = {};
    constructor(o: any) {
      this.caption = o.caption;
      this.value = o.value;
      this.menu = o.menu;
      this.disabled = Boolean(o.disabled);
      this.checkable = Boolean(o.checkable);
      this.checked = Boolean(o.checked);
    }
    on(nom: string, f: (item: MenuItem) => void) {
      (this.ecouteurs[nom] ??= []).push(f);
    }
    isDisabled() {
      return this.disabled;
    }
    setDisabled(disabled: boolean) {
      this.disabled = disabled;
    }
    cliquer() {
      for (const f of this.ecouteurs.click ?? []) f(this);
    }
  }
  class Menu {
    items: any[];
    cls: string | undefined;
    ecouteurs: Record<string, (() => void)[]> = {};
    constructor(o: any = {}) {
      this.items = o.items ?? [];
      this.cls = o.cls;
    }
    insertItem(index: number, item: any) {
      this.items.splice(index, 0, item);
    }
    removeItem(item: any) {
      this.items.splice(this.items.indexOf(item), 1);
    }
    on(nom: string, f: () => void) {
      (this.ecouteurs[nom] ??= []).push(f);
    }
    cacher() {
      for (const f of this.ecouteurs['hide:after'] ?? []) f();
    }
    show() {
      ouverts.push(this.items.map((i) => i.caption));
    }
  }
  const ouverts: string[][] = [];
  const natif = (...captions: string[]) => new Menu({ items: captions.map((caption) => new MenuItem({ caption })) });
  const vue = { ssMenu: natif('Couper', 'Copier'), viewModeMenu: natif('Copier'), imgMenu: natif('Image') };
  const tabMenu = natif('Insérer', 'Supprimer');
  const controleur = {
    getView: () => vue,
    showPopupMenu(menu: Menu, _options?: object, _clic?: object) {
      menu.show();
    },
  };
  const hideAll = vi.fn();
  const enableKeyEvents = vi.fn();
  const win = {
    document,
    SSE: {
      getController: (nom: string) => (nom === 'DocumentHolder' ? controleur : { getView: () => ({ tabMenu }) }),
    },
    Common: { UI: { Menu: Object.assign(Menu, { Manager: { hideAll } }), MenuItem } },
    Asc: { editor: { asc_enableKeyEvents: enableKeyEvents } },
  };
  return { win, vue, tabMenu, controleur, ouverts, hideAll, enableKeyEvents };
}

const ENTREES = [
  { id: 'reperage', label: 'Ouvrir dans le repérage' },
  { id: 'note', label: 'Ajouter une note', children: [{ id: 'interface', label: 'Interface entre lots' }] },
];

function installe(contexte: Contexte | null = { feuille: 'metre', lignes: ['l3'], colonnes: ['c2'] }) {
  vi.useFakeTimers();
  const e = editeur();
  const envoyer = vi.fn();
  const demandes = new DemandesContexte(envoyer);
  const source = {
    contexte: vi.fn((onglet?: boolean) =>
      contexte && onglet ? { feuille: contexte.feuille, onglet: true as const } : contexte,
    ),
  };
  const menu = new MenuContextuel(source, demandes, envoyer);
  expect(menu.installer(e.win)).toBe(true);
  const repondre = (items: unknown) => {
    const demande = envoyer.mock.calls.filter(([type]) => type === 'sheet:context').at(-1)![1];
    demandes.repondre({ requestId: demande.requestId, items });
  };
  return { ...e, envoyer, source, repondre };
}

/** Clic droit : sans lui, l'éditeur ne fait que mettre à jour un menu ouvert. */
const CLIC = { pageX: 0, pageY: 0 };

describe('menu du clic droit', () => {
  it('entrées de l’hôte en tête, puis un séparateur ; le choix renvoie son id et le contexte', async () => {
    const { controleur, vue, ouverts, envoyer, repondre, hideAll } = installe();
    controleur.showPopupMenu(vue.ssMenu, {}, CLIC);
    expect(hideAll).toHaveBeenCalled();
    expect(ouverts).toEqual([]);
    repondre(ENTREES);
    await vi.advanceTimersByTimeAsync(0);
    expect(ouverts).toEqual([['Ouvrir dans le repérage', 'Ajouter une note', '--', 'Couper', 'Copier']]);
    const note = vue.ssMenu.items[1];
    note.cliquer();
    expect(envoyer).not.toHaveBeenCalledWith('host:action', expect.anything());
    note.menu.items[0].cliquer();
    expect(envoyer).toHaveBeenCalledWith('host:action', {
      id: 'interface',
      context: { feuille: 'metre', lignes: ['l3'], colonnes: ['c2'] },
    });
    // Une nouvelle ouverture ne garde pas les entrées précédentes.
    controleur.showPopupMenu(vue.ssMenu, {}, CLIC);
    repondre([{ id: 'pieces', label: 'Ouvrir les pièces (3)' }]);
    await vi.advanceTimersByTimeAsync(0);
    expect(ouverts[1]).toEqual(['Ouvrir les pièces (3)', '--', 'Couper', 'Copier']);
  });

  it('sans réponse : le menu de l’éditeur seul au bout de 300 ms ; liste vide : tout de suite', async () => {
    const { controleur, vue, ouverts, repondre } = installe();
    controleur.showPopupMenu(vue.ssMenu, {}, CLIC);
    await vi.advanceTimersByTimeAsync(DELAI_CONTEXTE - 1);
    expect(ouverts).toEqual([]);
    await vi.advanceTimersByTimeAsync(1);
    expect(ouverts).toEqual([['Couper', 'Copier']]);
    controleur.showPopupMenu(vue.ssMenu, {}, CLIC);
    repondre([]);
    await vi.advanceTimersByTimeAsync(0);
    expect(ouverts[1]).toEqual(['Couper', 'Copier']);
  });

  it('mis à jour par l’éditeur pendant qu’il est ouvert, le menu ne se ferme pas ni ne change d’entrées', async () => {
    const { controleur, vue, envoyer, repondre, hideAll } = installe();
    for (const menu of [vue.ssMenu, vue.viewModeMenu]) {
      controleur.showPopupMenu(menu, {}, CLIC);
      repondre([ENTREES[0], { id: 'plans', label: 'Corriger les plans', disabled: true }]);
      await vi.advanceTimersByTimeAsync(0);
      hideAll.mockClear();
      envoyer.mockClear();
      const entrees = [...menu.items];
      // L'éditeur règle toutes les entrées de son menu, puis le montre sans clic.
      for (const item of menu.items) item.setDisabled(false);
      controleur.showPopupMenu(menu, {}, undefined);
      expect(menu.items).toEqual(entrees);
      expect(menu.items.slice(0, 3).map((item) => item.isDisabled())).toEqual([false, true, false]);
      menu.items[1].cliquer();
      expect(hideAll).not.toHaveBeenCalled();
      expect(envoyer).not.toHaveBeenCalled();
    }
  });

  it('un clic ou une touche pendant l’attente annule l’ouverture', async () => {
    const { controleur, vue, ouverts, repondre } = installe();
    controleur.showPopupMenu(vue.ssMenu, {}, CLIC);
    document.dispatchEvent(new Event('pointerdown'));
    repondre(ENTREES);
    await vi.advanceTimersByTimeAsync(0);
    expect(ouverts).toEqual([]);
  });

  it('hors classeur lié et pour les autres menus, l’éditeur ouvre tout de suite, sans demande', () => {
    const { controleur, vue, ouverts, envoyer } = installe(null);
    controleur.showPopupMenu(vue.ssMenu, {}, CLIC);
    controleur.showPopupMenu(vue.imgMenu);
    expect(ouverts).toEqual([['Couper', 'Copier'], ['Image']]);
    expect(envoyer).not.toHaveBeenCalled();
  });

  it('entrée cochée : coche de l’éditeur ; ses voisines non cochées dans le même retrait du sous-menu', async () => {
    const { controleur, vue, ouverts, envoyer, repondre } = installe();
    controleur.showPopupMenu(vue.ssMenu, {}, CLIC);
    repondre([
      { id: 'notas', label: 'Afficher les notas', checked: true },
      {
        id: 'lot',
        label: 'Lot',
        children: [
          { id: 'lot-02', label: '02 Gros œuvre' },
          { id: 'lot-03', label: '03 Charpente', checked: true },
        ],
      },
    ]);
    await vi.advanceTimersByTimeAsync(0);
    expect(ouverts).toEqual([['Afficher les notas', 'Lot', '--', 'Couper', 'Copier']]);
    const [notas, lot] = vue.ssMenu.items;
    expect([notas.checkable, notas.checked]).toEqual([true, true]);
    expect([lot.checkable, lot.checked]).toEqual([false, false]);
    expect(lot.menu.cls).toBe('shifted-right');
    expect(lot.menu.items.map((i: any) => [i.caption, i.checkable, i.checked])).toEqual([
      ['02 Gros œuvre', false, false],
      ['03 Charpente', true, true],
    ]);
    // Une entrée cochée se choisit comme les autres.
    lot.menu.items[1].cliquer();
    expect(envoyer).toHaveBeenLastCalledWith('host:action', {
      id: 'lot-03',
      context: { feuille: 'metre', lignes: ['l3'], colonnes: ['c2'] },
    });
  });

  it('lecture seule : les entrées de l’hôte en tête du menu de lecture', async () => {
    const { controleur, vue, ouverts, repondre } = installe();
    controleur.showPopupMenu(vue.viewModeMenu, {}, CLIC);
    repondre(ENTREES.slice(0, 1));
    await vi.advanceTimersByTimeAsync(0);
    expect(ouverts).toEqual([['Ouvrir dans le repérage', '--', 'Copier']]);
  });

  it('onglet : même échange avec onglet: true ; les entrées partent à la fermeture et au clic droit suivant', async () => {
    const { tabMenu, ouverts, envoyer, repondre, source, enableKeyEvents } = installe();
    tabMenu.show();
    expect(source.contexte).toHaveBeenLastCalledWith(true);
    expect(envoyer).toHaveBeenLastCalledWith('sheet:context', { requestId: 'ctx-1', feuille: 'metre', onglet: true });
    repondre([{ id: 'plan', label: 'Ouvrir le plan du RDC' }]);
    await vi.advanceTimersByTimeAsync(0);
    expect(ouverts).toEqual([['Ouvrir le plan du RDC', '--', 'Insérer', 'Supprimer']]);
    tabMenu.items[0].cliquer();
    expect(envoyer).toHaveBeenLastCalledWith('host:action', {
      id: 'plan',
      context: { feuille: 'metre', onglet: true },
    });
    tabMenu.cacher();
    expect(tabMenu.items.map((i: any) => i.caption)).toEqual(['Insérer', 'Supprimer']);

    tabMenu.show();
    repondre([{ id: 'plan', label: 'Ouvrir le plan du RDC' }]);
    await vi.advanceTimersByTimeAsync(0);
    document.dispatchEvent(new Event('contextmenu'));
    expect(tabMenu.items.map((i: any) => i.caption)).toEqual(['Insérer', 'Supprimer']);

    // Ouverture annulée : le clavier de la feuille, coupé pour le menu, est rendu.
    tabMenu.show();
    document.dispatchEvent(new Event('keydown'));
    await vi.advanceTimersByTimeAsync(DELAI_CONTEXTE);
    expect(enableKeyEvents).toHaveBeenCalledWith(true);
  });
});
