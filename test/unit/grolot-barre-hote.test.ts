import { afterEach, describe, expect, it, vi } from 'vitest';
import { BarreHote } from '../../lib/grolot/barre-hote';

function editeur(): { frame: HTMLIFrameElement; doc: Document } {
  const frame = document.createElement('iframe');
  document.body.appendChild(frame);
  const doc = frame.contentDocument!;
  doc.body.innerHTML = `
    <section id="box-document-title" style="background: rgb(68, 105, 149)"><div class="hedset" id="rapide"></div><div id="id-box-doc-name"><input id="title-doc-name" value="acte.docx"></div><div class="hedset" id="utilisateur"></div></section>
    <div class="box-tabs"><section id="box-right-btn-group"><div class="hedset" id="edition"></div></section></div>`;
  return { frame, doc };
}

afterEach(() => {
  document.body.innerHTML = '';
  vi.useRealTimers();
});

describe('BarreHote', () => {
  it('ne touche pas l’éditeur tant que l’hôte n’a rien envoyé', () => {
    const { doc } = editeur();
    new BarreHote(vi.fn()).rendre();
    expect(doc.getElementById('grolot-etat')).toBeNull();
    expect(doc.getElementById('grolot-barre-css')).toBeNull();
  });

  it('montre l’état après le nom du fichier : icône seule une fois enregistré', () => {
    const { doc } = editeur();
    const barre = new BarreHote(vi.fn());
    expect(barre.recevoir('host:status', { state: 'saved' })).toBe(true);
    const etat = doc.getElementById('grolot-etat')!;
    expect(doc.getElementById('grolot-etat-place')!.previousElementSibling!.id).toBe('title-doc-name');
    expect(etat.hidden).toBe(false);
    expect(etat.textContent).toBe('');
    expect(etat.title).toBe('Enregistré dans Grolot');
  });

  it('n’affiche « Enregistrement… » qu’après 300 ms d’envoi', () => {
    vi.useFakeTimers();
    const { doc } = editeur();
    const barre = new BarreHote(vi.fn());
    barre.recevoir('host:status', { state: 'saving' });
    expect(doc.getElementById('grolot-etat')!.textContent).toBe('');
    vi.advanceTimersByTime(300);
    expect(doc.getElementById('grolot-etat')!.textContent).toBe('Enregistrement…');
    barre.recevoir('host:status', { state: 'saved' });
    expect(doc.getElementById('grolot-etat')!.textContent).toBe('');
  });

  it('hors ligne : « En attente du réseau » et Réessayer renvoie host:action', () => {
    const { doc } = editeur();
    const envoyer = vi.fn();
    const barre = new BarreHote(envoyer);
    barre.recevoir('host:status', { state: 'waiting' });
    const etat = doc.getElementById('grolot-etat')!;
    expect(etat.textContent).toContain('En attente du réseau');
    // Vrai pour une saisie à envoyer comme pour une feuille à mettre à jour.
    expect(etat.title).toBe('Reprise automatique au retour du réseau');
    etat.querySelector('button')!.click();
    expect(envoyer).toHaveBeenCalledWith('host:action', { id: 'retry' });
  });

  it('propose les vues de l’hôte en sélecteur et renvoie le choix', () => {
    const { doc } = editeur();
    const envoyer = vi.fn();
    const barre = new BarreHote(envoyer);
    barre.recevoir('host:views', {
      items: [
        { id: 'classeur', label: 'Classeur' },
        { id: 'grille', label: 'Grille' },
      ],
      current: 'classeur',
    });
    const groupe = doc.getElementById('box-right-btn-group')!;
    expect(groupe.firstElementChild!.id).toBe('grolot-vues');
    const bouton = doc.querySelector<HTMLButtonElement>('#grolot-vues > button')!;
    expect(bouton.textContent).toBe('Classeur');
    bouton.click();
    const items = [...doc.querySelectorAll<HTMLButtonElement>('#grolot-vues-menu button')];
    expect(items.map((item) => [item.textContent, item.getAttribute('aria-checked')])).toEqual([
      ['Classeur', 'true'],
      ['Grille', 'false'],
    ]);
    items[1]!.click();
    expect(envoyer).toHaveBeenCalledWith('host:view', { id: 'grille' });
    expect(doc.getElementById('grolot-vues-menu')).toBeNull();
  });

  it('une liste de vues vide retire le sélecteur ; un nouveau fichier vide la barre', () => {
    const { doc } = editeur();
    const barre = new BarreHote(vi.fn());
    barre.recevoir('host:views', { items: [{ id: 'classeur', label: 'Classeur' }], current: 'classeur' });
    barre.recevoir('host:status', { state: 'saved' });
    barre.recevoir('host:views', { items: [] });
    expect(doc.getElementById('grolot-vues')!.hidden).toBe(true);
    barre.reinitialiser();
    expect(doc.getElementById('grolot-etat')!.hidden).toBe(true);
  });

  it('pièce : état et action à droite de la ligne du titre ; le clic renvoie host:action', () => {
    const { doc } = editeur();
    const envoyer = vi.fn();
    const barre = new BarreHote(envoyer);
    expect(
      barre.recevoir('host:piece', {
        status: { label: 'En cours', tone: 'neutral' },
        action: { id: 'mark-ready', label: 'Marquer prête', disabled: false, busy: false },
      }),
    ).toBe(true);
    const piece = doc.getElementById('grolot-piece')!;
    expect(piece.nextElementSibling!.id).toBe('utilisateur');
    expect(piece.hidden).toBe(false);
    expect(piece.querySelector('.etat')!.textContent).toBe('En cours');
    const bouton = piece.querySelector('button')!;
    expect(bouton.textContent).toBe('Marquer prête');
    expect(bouton.style.color).toBe('rgb(68, 105, 149)');
    bouton.click();
    expect(envoyer).toHaveBeenCalledWith('host:action', { id: 'mark-ready' });
  });

  it('pièce : action en cours ou désactivée sans envoi ; null retire le groupe', () => {
    const { doc } = editeur();
    const envoyer = vi.fn();
    const barre = new BarreHote(envoyer);
    barre.recevoir('host:piece', {
      status: { label: 'Prête', tone: 'success' },
      action: { id: 'mark-ready', label: 'Prête', disabled: true, busy: false },
    });
    const piece = doc.getElementById('grolot-piece')!;
    expect(piece.querySelector('.etat svg')).not.toBeNull();
    const bouton = piece.querySelector('button')!;
    expect(bouton.disabled).toBe(true);
    bouton.click();
    barre.recevoir('host:piece', {
      status: { label: 'En cours', tone: 'neutral' },
      action: { id: 'mark-ready', label: 'Marquer prête', busy: true },
    });
    expect(bouton.getAttribute('aria-busy')).toBe('true');
    expect(bouton.disabled).toBe(true);
    expect(envoyer).not.toHaveBeenCalled();
    barre.recevoir('host:piece', { status: null, action: null });
    expect(piece.hidden).toBe(true);
    barre.recevoir('host:piece', { status: { label: 'En cours', tone: 'neutral' }, action: null });
    expect(piece.hidden).toBe(false);
    barre.reinitialiser();
    expect(piece.hidden).toBe(true);
  });
});
