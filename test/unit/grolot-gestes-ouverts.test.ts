import { afterEach, describe, expect, it } from 'vitest';
import { changeLesRangs, deplaceLesPlaces, GestesOuverts } from '../../lib/grolot/gestes-ouverts';
import { demanderNom } from '../../lib/grolot/nom-feuille';

describe('gestes que l’éditeur retient par leur place', () => {
  afterEach(() => document.body.replaceChildren());

  const monter = (editor: any = {}) => {
    const cadre = document.implementation.createHTMLDocument();
    const gestes = new GestesOuverts({ document: cadre, Asc: { editor } }, document);
    const dire = (type: string) => cadre.body.dispatchEvent(new Event(type, { bubbles: true }));
    return { cadre, dire, ouvert: () => gestes.ouvert() };
  };

  it('une fenêtre de l’éditeur, jusqu’à sa fermeture', () => {
    const { cadre, ouvert } = monter();
    expect(ouvert()).toBe(false);
    cadre.body.innerHTML = '<div class="modals-mask" counter="1"></div>';
    expect(ouvert()).toBe(true);
    // Refermée, l'éditeur garde son voile, compté à zéro.
    cadre.querySelector('.modals-mask')!.setAttribute('counter', '0');
    expect(ouvert()).toBe(false);
  });

  it('un nom d’onglet en cours de frappe, une plage en cours de choix', () => {
    const { cadre, ouvert } = monter();
    cadre.body.innerHTML = '<li><span><input class="inline-rename"></span></li>';
    expect(ouvert()).toBe(true);
    expect(monter({ wb: { selectionDialogMode: true } }).ouvert()).toBe(true);
    expect(monter({ wb: { selectionDialogMode: false } }).ouvert()).toBe(false);
  });

  it('le bouton de la souris tenu, même déplacé hors du cadre, jusqu’à ce qu’il soit lâché', () => {
    const { cadre, dire, ouvert } = monter();
    const bouger = (buttons: number) =>
      cadre.body.dispatchEvent(Object.assign(new Event('pointermove', { bubbles: true }), { buttons }));
    bouger(0);
    expect(ouvert()).toBe(false);
    dire('pointerdown');
    expect(ouvert()).toBe(true);
    bouger(1);
    expect(ouvert()).toBe(true);
    // Majuscule tenue pendant qu'on étend une plage.
    dire('keydown');
    bouger(1);
    expect(ouvert()).toBe(true);
    dire('pointerup');
    expect(ouvert()).toBe(false);
    // Lâché là où l'éditeur ne l'a pas vu.
    dire('pointerdown');
    bouger(0);
    expect(ouvert()).toBe(false);
  });

  it('un onglet qu’on glisse, même redessiné avant la fin', () => {
    for (const fin of ['dragend', 'drop', 'pointermove']) {
      const { cadre, dire, ouvert } = monter();
      dire('pointerdown');
      dire('dragstart');
      cadre.body.dispatchEvent(Object.assign(new Event('pointercancel', { bubbles: true }), { pointerType: 'mouse' }));
      expect(ouvert()).toBe(true);
      dire('dragover');
      expect(ouvert()).toBe(true);
      dire(fin);
      expect(ouvert()).toBe(false);
    }
  });

  it('le nom demandé pour une feuille à copier', async () => {
    const { ouvert } = monter();
    const nom = demanderNom(document, []);
    expect(ouvert()).toBe(true);
    document.querySelector<HTMLButtonElement>('[data-action="annuler"]')!.click();
    expect(await nom).toBeNull();
    expect(ouvert()).toBe(false);
  });

  it('seul ce qui change une place attend ; seul un rang change un onglet', () => {
    const cas = [
      [{ op: 'feuille.creer' }, true, true],
      [{ op: 'feuille.supprimer' }, true, true],
      [{ op: 'feuille.modifier', position: 0 }, true, true],
      [{ op: 'feuille.modifier', volets: {} }, false, false],
      [{ op: 'lignes.inserer' }, true, false],
      [{ op: 'colonnes.supprimer' }, true, false],
      [{ op: 'ligne.modifier' }, false, false],
      [{ op: 'cellules.ecrire' }, false, false],
    ] as const;
    for (const [operation, place, rang] of cas)
      expect([deplaceLesPlaces(operation), changeLesRangs(operation)]).toEqual([place, rang]);
  });
});
