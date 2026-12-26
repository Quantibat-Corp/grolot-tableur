import { afterEach, describe, expect, it, vi } from 'vitest';
import { BarreHote } from '../../lib/grolot/barre-hote';
import { lireModule } from '../../lib/grolot/module-hote';

function editeur(): Document {
  const frame = document.createElement('iframe');
  document.body.appendChild(frame);
  const doc = frame.contentDocument!;
  doc.body.innerHTML = `
    <section id="box-document-title" style="background: rgb(64, 134, 90)"><div class="hedset" id="rapide"></div><div id="id-box-doc-name"><input id="title-doc-name" value="Classeur.xlsx"></div><div class="hedset" id="utilisateur"></div></section>
    <div class="box-tabs"><section id="box-right-btn-group"><div class="hedset" id="edition"></div></section></div>`;
  return doc;
}

const MODULE = {
  selectors: [
    {
      id: 'scenario',
      label: 'Scénario',
      items: [
        { id: 'a', label: 'Scénario A' },
        { id: 'b', label: 'Scénario B' },
        { id: 'c', label: 'Scénario C' },
      ],
      current: 'a',
    },
  ],
  actions: [
    { id: 'remplir', label: 'Remplir les DPGF de l’acheteur', tone: 'primary' },
    { id: 'comparer', label: 'Comparer', tone: 'default' },
  ],
  menu: {
    label: 'Autres actions',
    items: [
      { id: 'exporter', label: 'Exporter' },
      { separator: true },
      { id: 'verrouiller', label: 'Verrouiller', disabled: true },
      { id: 'dupliquer', label: 'Dupliquer' },
    ],
  },
};

const touche = (doc: Document, key: string) => {
  const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true });
  doc.body.dispatchEvent(event);
  return event;
};

afterEach(() => {
  document.body.innerHTML = '';
});

describe('lireModule', () => {
  it('garde ce qui est bien formé et retombe sur les valeurs par défaut', () => {
    expect(
      lireModule({
        selectors: [{ id: 's', label: 'S', items: [{ id: 'x', label: 'X' }, { id: 1 }] }, { id: 's2' }],
        actions: [{ id: 'a', label: 'A', tone: 'bizarre', busy: 'oui' }, { label: 'sans id' }],
        menu: { label: 'Menu', items: [{ separator: true }, { id: 'm', label: 'M', disabled: true }, { id: 'n' }] },
      }),
    ).toEqual({
      selectors: [{ id: 's', label: 'S', items: [{ id: 'x', label: 'X' }], current: null }],
      actions: [{ id: 'a', label: 'A', tone: 'default', disabled: false, busy: false }],
      menu: { label: 'Menu', items: [{ separator: true }, { id: 'm', label: 'M', disabled: true }] },
    });
  });

  it('infobulle : gardée quand elle est un texte non vide', () => {
    expect(
      lireModule({
        actions: [
          { id: 'a', label: 'A', disabled: true, hint: '2 cellules en erreur' },
          { id: 'b', label: 'B', hint: '' },
        ],
        menu: {
          label: 'Menu',
          items: [
            { id: 'm', label: 'M', disabled: true, hint: '2 cellules en erreur' },
            { id: 'n', label: 'N', hint: 3 },
          ],
        },
      }),
    ).toEqual({
      selectors: [],
      actions: [
        { id: 'a', label: 'A', tone: 'default', disabled: true, busy: false, hint: '2 cellules en erreur' },
        { id: 'b', label: 'B', tone: 'default', disabled: false, busy: false },
      ],
      menu: {
        label: 'Menu',
        items: [
          { id: 'm', label: 'M', disabled: true, hint: '2 cellules en erreur' },
          { id: 'n', label: 'N', disabled: false },
        ],
      },
    });
  });

  it('rien à montrer : null ; un menu sans entrée ni libellé ne compte pas', () => {
    expect(lireModule(null)).toBeNull();
    expect(lireModule({ selectors: [], actions: [], menu: null })).toBeNull();
    expect(lireModule({ menu: { label: 'M', items: [{ separator: true }] } })).toBeNull();
    expect(lireModule({ menu: { items: [{ id: 'm', label: 'M' }] } })).toBeNull();
  });
});

describe('module de l’hôte dans la rangée du titre', () => {
  it('sélecteurs, actions puis « … », avant le groupe de l’utilisateur ; à la place de la pièce', () => {
    const doc = editeur();
    const barre = new BarreHote(vi.fn());
    barre.recevoir('host:piece', { status: { label: 'En cours', tone: 'neutral' }, action: null });
    expect(barre.recevoir('host:module', MODULE)).toBe(true);
    const module = doc.getElementById('grolot-module')!;
    expect(module.getAttribute('role')).toBe('toolbar');
    expect(module.nextElementSibling!.id).toBe('utilisateur');
    expect([...module.querySelectorAll('button')].map((b) => [b.className, b.textContent])).toEqual([
      ['selecteur', 'Scénario A'],
      ['action primary', 'Remplir les DPGF de l’acheteur'],
      ['action default', 'Comparer'],
      ['autres', ''],
    ]);
    expect(module.querySelector('.selecteur')!.getAttribute('aria-label')).toBe('Scénario : Scénario A');
    expect(module.querySelector('.autres')!.getAttribute('aria-label')).toBe('Autres actions');
    expect(doc.querySelector<HTMLElement>('.action.primary')!.style.color).toBe('rgb(64, 134, 90)');
    expect(doc.getElementById('grolot-piece')?.hidden ?? true).toBe(true);
  });

  it('sélecteur : courant en gras, flèches et Entrée choisissent, host:select', () => {
    const doc = editeur();
    const envoyer = vi.fn();
    new BarreHote(envoyer).recevoir('host:module', MODULE);
    const bouton = doc.querySelector<HTMLButtonElement>('#grolot-module .selecteur')!;
    bouton.click();
    expect(bouton.getAttribute('aria-expanded')).toBe('true');
    const menu = doc.getElementById('grolot-module-menu-scenario')!;
    expect(menu.classList.contains('dense')).toBe(true);
    expect(menu.querySelector('button.courante')!.textContent).toBe('Scénario A');
    expect(doc.activeElement!.textContent).toBe('Scénario A');
    expect(touche(doc, 'ArrowDown').defaultPrevented).toBe(true);
    touche(doc, 'ArrowDown');
    touche(doc, 'ArrowDown');
    expect(menu.querySelector('.actif')!.textContent).toBe('Scénario A');
    touche(doc, 'ArrowUp');
    touche(doc, 'Enter');
    expect(envoyer).toHaveBeenCalledWith('host:select', { id: 'scenario', value: 'c' });
    expect(doc.getElementById('grolot-module-menu-scenario')).toBeNull();
    expect(bouton.getAttribute('aria-expanded')).toBe('false');
  });

  it('« … » : séparateurs, entrée désactivée sautée et inerte, Échap et clic dehors ferment', () => {
    const doc = editeur();
    const envoyer = vi.fn();
    new BarreHote(envoyer).recevoir('host:module', MODULE);
    const autres = doc.querySelector<HTMLButtonElement>('#grolot-module .autres')!;
    autres.click();
    let menu = doc.getElementById('grolot-module-menu')!;
    expect(menu.style.right).not.toBe('');
    expect(menu.querySelectorAll('[role="separator"]')).toHaveLength(1);
    const desactivee = [...menu.querySelectorAll<HTMLButtonElement>('button')].find(
      (b) => b.textContent === 'Verrouiller',
    )!;
    expect(desactivee.disabled).toBe(true);
    desactivee.click();
    expect(envoyer).not.toHaveBeenCalled();
    touche(doc, 'ArrowDown');
    expect(menu.querySelector('.actif')!.textContent).toBe('Dupliquer');
    touche(doc, 'Escape');
    expect(doc.getElementById('grolot-module-menu')).toBeNull();
    expect(doc.activeElement).toBe(autres);

    autres.click();
    doc.body.dispatchEvent(new Event('pointerdown', { bubbles: true }));
    expect(doc.getElementById('grolot-module-menu')).toBeNull();

    autres.click();
    menu = doc.getElementById('grolot-module-menu')!;
    menu.querySelector<HTMLButtonElement>('button')!.click();
    expect(envoyer).toHaveBeenCalledWith('host:action', { id: 'exporter' });
    // Un second clic sur « … » ferme son menu.
    autres.click();
    autres.click();
    expect(doc.getElementById('grolot-module-menu')).toBeNull();
  });

  it('actions : host:action ; désactivée ou en cours, rien ne part et l’état est annoncé', () => {
    const doc = editeur();
    const envoyer = vi.fn();
    const barre = new BarreHote(envoyer);
    barre.recevoir('host:module', MODULE);
    doc.querySelector<HTMLButtonElement>('.action.default')!.click();
    expect(envoyer).toHaveBeenCalledWith('host:action', { id: 'comparer' });
    barre.recevoir('host:module', {
      ...MODULE,
      actions: [
        { ...MODULE.actions[0], busy: true },
        { ...MODULE.actions[1], disabled: true },
      ],
    });
    const [principale, autre] = doc.querySelectorAll<HTMLButtonElement>('#grolot-module .action');
    expect([principale.disabled, principale.getAttribute('aria-busy')]).toEqual([true, 'true']);
    expect([autre.disabled, autre.getAttribute('aria-busy')]).toEqual([true, 'false']);
    principale.click();
    autre.click();
    expect(envoyer).toHaveBeenCalledTimes(1);
  });

  it('infobulle posée sur l’action et sur l’entrée du « … »', () => {
    const doc = editeur();
    new BarreHote(vi.fn()).recevoir('host:module', {
      ...MODULE,
      actions: [{ id: 'remplir', label: 'Remplir', tone: 'primary', disabled: true, hint: '2 cellules en erreur' }],
      menu: {
        label: 'Autres actions',
        items: [{ id: 'verrouiller', label: 'Verrouiller', disabled: true, hint: '2 cellules en erreur' }],
      },
    });
    expect(doc.querySelector<HTMLButtonElement>('.action.primary')!.title).toBe('2 cellules en erreur');
    doc.querySelector<HTMLButtonElement>('#grolot-module .autres')!.click();
    expect(doc.querySelector<HTMLButtonElement>('#grolot-module-menu button')!.title).toBe('2 cellules en erreur');
  });

  it('un nouveau module ferme le menu ouvert ; null et un nouveau fichier retirent tout', () => {
    const doc = editeur();
    const barre = new BarreHote(vi.fn());
    barre.recevoir('host:module', MODULE);
    doc.querySelector<HTMLButtonElement>('#grolot-module .autres')!.click();
    // Même contenu : rien n'est reconstruit, le menu reste ouvert.
    barre.recevoir('host:module', structuredClone(MODULE));
    expect(doc.getElementById('grolot-module-menu')).not.toBeNull();
    barre.recevoir('host:module', { ...MODULE, actions: [] });
    expect(doc.getElementById('grolot-module-menu')).toBeNull();
    // null arrive vide de l'API d'intégration (charge absente) : les deux retirent le module.
    barre.recevoir('host:module', {});
    expect(doc.getElementById('grolot-module')!.hidden).toBe(true);
    barre.recevoir('host:module', MODULE);
    barre.recevoir('host:module', null as never);
    expect(doc.getElementById('grolot-module')!.hidden).toBe(true);
    barre.recevoir('host:module', MODULE);
    expect(doc.getElementById('grolot-module')!.hidden).toBe(false);
    barre.reinitialiser();
    expect(doc.getElementById('grolot-module')!.hidden).toBe(true);
  });

  it('les vues gardent leur menu, sans gras sur l’élément courant', () => {
    const doc = editeur();
    const barre = new BarreHote(vi.fn());
    barre.recevoir('host:views', {
      items: [
        { id: 'classeur', label: 'Classeur' },
        { id: 'grille', label: 'Grille' },
      ],
      current: 'classeur',
    });
    doc.querySelector<HTMLButtonElement>('#grolot-vues > button')!.click();
    const menu = doc.getElementById('grolot-vues-menu')!;
    expect(menu.classList.contains('dense')).toBe(false);
    expect(menu.getAttribute('role')).toBe('menu');
  });
});
