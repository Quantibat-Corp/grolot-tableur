import { describe, expect, it } from 'vitest';
import type { CelluleLue } from '../../lib/grolot/editeur';
import { feuilleVide, ident, Ombre, type FeuilleOmbre } from '../../lib/grolot/ombre';
import { Reecriture, referencesDe, referencesPerdues } from '../../lib/grolot/references';

const feuille = (id: string, nom: string, lignes = 5, colonnes = 4): FeuilleOmbre => ({
  ...feuilleVide(id, `ws-${id}`, nom),
  lignes: Array.from({ length: lignes }, (_, rang) => `${id}-l${rang}`),
  colonnes: Array.from({ length: colonnes }, (_, rang) => `${id}-c${rang}`),
});

describe('cases que lit une formule', () => {
  it('cases, plages, lignes et colonnes entières, avec leur feuille', () => {
    expect(referencesDe("=A1+$B$3*'L''été'!AA10+SUM(Un!A1:C3)")).toEqual([
      { feuille: undefined, l1: 0, c1: 0, l2: 0, c2: 0 },
      { feuille: undefined, l1: 2, c1: 1, l2: 2, c2: 1 },
      { feuille: "L'été", l1: 9, c1: 26, l2: 9, c2: 26 },
      { feuille: 'Un', l1: 0, c1: 0, l2: 2, c2: 2 },
    ]);
    expect(referencesDe('=SUM(B:C)+SUM(Un!2:4)')).toEqual([
      { feuille: undefined, l1: undefined, c1: 1, l2: undefined, c2: 2 },
      { feuille: 'Un', l1: 1, c1: undefined, l2: 3, c2: undefined },
    ]);
  });

  it('ni un texte, ni une fonction, ni un nom, ni un autre classeur', () => {
    expect(referencesDe('="A1"&LOG10(2)&_xlfn.SEQUENCE(3)&TOTAL_A1&[1]Feuil!A1&#REF!')).toEqual([]);
  });
});

describe('formule récrite par l’éditeur, ou retapée', () => {
  const monter = () => {
    const [un, deux] = [feuille('u', 'Un'), feuille('d', 'Deux')];
    const reecriture = new Reecriture([un, deux]);
    return {
      un,
      deux,
      reecriture,
      suit: (avant: string, apres: string, ici = 'd') => reecriture.suit(avant, apres, ici),
    };
  };

  it('suit une ligne ou une colonne insérée, et rien d’autre', () => {
    const { un, suit } = monter();
    un.lignes.splice(1, 0, 'neuve');
    expect(suit('=Un!B2*2', '=Un!B3*2')).toBe(true);
    expect(suit('=Un!B2*2', '=Un!B5*2')).toBe(false);
    expect(suit('=Un!B2*2', '=Un!C3*2')).toBe(false);
    expect(suit('=Un!B1*2', '=Un!B1*2')).toBe(true);
    expect(suit('=B2*2', '=B3*2', 'u')).toBe(true);
    expect(suit('=B2*2', '=B3*2', 'd')).toBe(false);
    expect(suit('=SUM(Un!B1:B3)', '=SUM(Un!B1:B4)')).toBe(true);
    expect(suit('=SUM(Un!B1:B3)', '=SUM(Un!B2:B4)')).toBe(false);
    expect(suit('=SUM(Un!1:3)', '=SUM(Un!1:4)')).toBe(true);
    const colonnes = monter();
    colonnes.un.colonnes.splice(0, 0, 'neuve');
    expect(colonnes.suit('=SUM(Un!A:B)', '=SUM(Un!B:C)')).toBe(true);
    expect(colonnes.suit('=SUM(Un!A:B)', '=SUM(Un!A:C)')).toBe(false);
  });

  it('suit un nom de feuille, et la feuille qu’il désigne', () => {
    const { un, deux, suit } = monter();
    [un.nom, deux.nom] = ['Deux', "L'été"];
    expect(suit('=Un!B2*2', '=Deux!B2*2')).toBe(true);
    expect(suit('=Un!B2*2', "='L''été'!B2*2")).toBe(false);
    expect(suit('=Un!B2*2', '=Deux!B4*2')).toBe(false);
  });

  it('laisse le doute à l’éditeur : ligne retirée, au-delà de la copie, feuille inconnue', () => {
    const { un, suit } = monter();
    un.lignes.splice(2, 1);
    expect(suit('=SUM(Un!B1:B3)', '=SUM(Un!B1:B2)')).toBe(true);
    expect(suit('=Un!B3*2', '=#REF!*2')).toBe(true);
    expect(suit('=Un!B90*2', '=Un!B89*2')).toBe(true);
    expect(suit('=Ailleurs!B3*2', '=Ailleurs!B4*2')).toBe(true);
    expect(suit('=Un!B1*2', '=Un!B1*3')).toBe(false);
  });
});

describe('références perdues', () => {
  const erreur = (f: string): CelluleLue => ({ t: 'e', v: '#REF!', f });

  it('la formule qui a perdu ses cases, et celles qui la lisent, même d’une autre feuille', () => {
    const [un, deux] = [feuille('u', 'Un'), feuille('d', 'Deux')];
    const poser = (ou: FeuilleOmbre, l: number, c: number, cellule: CelluleLue) => {
      const id = ident(ou.lignes[l], ou.colonnes[c]);
      ou.cellules.set(id, cellule);
      return id;
    };
    const directe = poser(un, 0, 0, erreur('=#REF!*4'));
    const lectrice = poser(deux, 1, 1, erreur('=SUM(Un!A1:B2)'));
    const suivante = poser(deux, 2, 1, erreur('=B2+1'));
    const absente = poser(deux, 3, 1, erreur('=[1]Feuil!A1'));
    const enTexte = poser(deux, 4, 1, erreur('=[1]Feuil!A1&"#REF!"'));
    const boucle = poser(un, 3, 0, erreur('=A4'));
    const perdue = referencesPerdues([un, deux]);
    expect([directe, boucle].map((id) => perdue(un, id))).toEqual([true, false]);
    expect([lectrice, suivante, absente, enTexte].map((id) => perdue(deux, id))).toEqual([true, true, false, false]);
  });

  it('leur erreur part à Grolot, qui gardait un nombre ; celle du fichier absent n’y part pas', () => {
    const ombre = new Ombre();
    ombre.sansFichier = true;
    const un = feuille('u', 'Un', 3, 1);
    ombre.feuilles.push(un);
    const cases = ['=#REF!*4', '=A1+1', '=[1]Feuil!A1'].map((f, rang) => [ident(un.lignes[rang], 'u-c0'), f] as const);
    for (const [id, f] of cases) {
      un.cellules.set(id, erreur(f));
      un.tenus.set(id, { t: 'n', v: '8' });
    }
    ombre.rendreLesReferencesPerdues();
    expect([...un.tenus.keys()]).toEqual([cases[2][0]]);
    expect(cases.map(([id]) => un.cellules.get(id)?.v)).toEqual(['8', '8', '#REF!']);
    expect([...ombre.recalculees]).toEqual(['ws-u']);
    const [avec] = [new Ombre()];
    avec.feuilles.push(un);
    avec.rendreLesReferencesPerdues();
    expect(avec.recalculees.size).toBe(0);
  });
});
