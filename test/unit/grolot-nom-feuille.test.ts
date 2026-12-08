import { afterEach, describe, expect, it, vi } from 'vitest';
import { demanderNom, motifNom, NomFeuille } from '../../lib/grolot/nom-feuille';

describe('motifNom', () => {
  it('exige un nom', () => {
    expect(motifNom('   ', [])).toBe('Nom requis.');
  });

  it('refuse un nom déjà pris sans tenir compte de la casse', () => {
    expect(motifNom('métré', ['Métré', 'Chiffrage'])).toBe('Une feuille porte déjà ce nom.');
  });

  it('applique les règles d’Excel', () => {
    expect(motifNom('a'.repeat(32), [])).toBe('31 caractères au plus.');
    expect(motifNom('Lot 1/2', [])).toBe('Caractères interdits : \\ / ? * [ ] :');
    expect(motifNom("'Notes", [])).toBe('Pas d’apostrophe au début ni à la fin.');
  });

  it('accepte un nom libre', () => {
    expect(motifNom(' Menuiseries ', ['Métré'])).toBeNull();
  });
});

describe('demanderNom', () => {
  afterEach(() => document.getElementById('grolot-nom-feuille')?.remove());

  const saisir = (valeur: string) => {
    const champ = document.querySelector('#grolot-nom-feuille input') as HTMLInputElement;
    champ.value = valeur;
    champ.dispatchEvent(new Event('input'));
    return champ;
  };

  it('garde « Ajouter » désactivé tant que le nom ne convient pas, puis rend le nom saisi', async () => {
    const reponse = demanderNom(document, ['Métré']);
    const bouton = document.querySelector('#grolot-nom-feuille button[type="submit"]') as HTMLButtonElement;
    expect(bouton.disabled).toBe(true);
    saisir('MÉTRÉ');
    expect(bouton.disabled).toBe(true);
    expect(document.querySelector('#grolot-nom-feuille .motif')?.textContent).toBe('Une feuille porte déjà ce nom.');
    saisir('  Menuiseries ');
    expect(bouton.disabled).toBe(false);
    (document.querySelector('#grolot-nom-feuille form') as HTMLFormElement).requestSubmit();
    await expect(reponse).resolves.toBe('Menuiseries');
    expect(document.getElementById('grolot-nom-feuille')).toBeNull();
  });

  it('rend null à l’annulation et avec Échap', async () => {
    const annulee = demanderNom(document, []);
    (document.querySelector('[data-action="annuler"]') as HTMLButtonElement).click();
    await expect(annulee).resolves.toBeNull();
    const echap = demanderNom(document, []);
    saisir('Notes').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await expect(echap).resolves.toBeNull();
  });
});

describe('NomFeuille', () => {
  afterEach(() => document.getElementById('grolot-nom-feuille')?.remove());

  const api = () => {
    const noms = ['DPGF', 'Métré'];
    return {
      asc_getWorksheetsCount: () => noms.length,
      asc_getWorksheetName: (index: number) => noms[index],
      asc_addWorksheet: vi.fn(),
      asc_insertWorksheet: vi.fn(),
      asc_copyWorksheet: vi.fn(),
    };
  };

  it('laisse passer sans dialogue une feuille créée par l’API de construction (alignement sur Grolot)', () => {
    const editeur = { ...api(), evalCommand: true };
    const { asc_addWorksheet: ajout, asc_insertWorksheet: insertion } = editeur;
    new NomFeuille(document).installer({ Asc: { editor: editeur } });
    editeur.asc_addWorksheet('Chiffrage');
    editeur.asc_insertWorksheet(['Variantes']);
    expect(ajout).toHaveBeenCalledWith('Chiffrage');
    expect(insertion).toHaveBeenCalledWith(['Variantes']);
    expect(document.getElementById('grolot-nom-feuille')).toBeNull();
  });

  it('n’ajoute la feuille qu’avec le nom saisi', async () => {
    const editeur = api();
    const { asc_addWorksheet: ajout } = editeur;
    new NomFeuille(document).installer({ Asc: { editor: editeur } });
    editeur.asc_addWorksheet('Feuil3');
    expect(ajout).not.toHaveBeenCalled();
    const champ = document.querySelector('#grolot-nom-feuille input') as HTMLInputElement;
    champ.value = 'Menuiseries';
    champ.dispatchEvent(new Event('input'));
    (document.querySelector('#grolot-nom-feuille form') as HTMLFormElement).requestSubmit();
    await vi.waitFor(() => expect(ajout).toHaveBeenCalledWith('Menuiseries'));
  });

  it('ne crée rien si l’utilisateur annule une insertion', async () => {
    const editeur = api();
    const { asc_insertWorksheet: insertion } = editeur;
    new NomFeuille(document).installer({ Asc: { editor: editeur } });
    editeur.asc_insertWorksheet(['Feuil3']);
    (document.querySelector('[data-action="annuler"]') as HTMLButtonElement).click();
    await new Promise((fin) => setTimeout(fin, 0));
    expect(insertion).not.toHaveBeenCalled();
  });
});
