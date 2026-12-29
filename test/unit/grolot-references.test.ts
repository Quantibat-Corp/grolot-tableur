import { describe, expect, it } from 'vitest';
import type { CelluleLue } from '../../lib/grolot/editeur';
import { feuilleVide, ident, Ombre, type FeuilleOmbre, type Structure } from '../../lib/grolot/ombre';
import { aPerduSesCases, erreursDues, Reecriture, referencesDe } from '../../lib/grolot/references';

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
  /** `=Un!B2` lue de la feuille « Deux », après ces gestes. */
  const monter = (...gestes: Structure[]) => {
    const [un, deux] = [feuille('u', 'Un'), feuille('d', 'Deux')];
    const feuilles = [un, deux];
    const reecriture = new Reecriture(feuilles, gestes);
    const suit = (avant: string, apres: string, ici = 'd') => reecriture.suit(avant, apres, ici);
    const differe = (formule: string, ici = 'd') => reecriture.differeAilleurs(formule, ici);
    return { un, deux, feuilles, suit, differe };
  };
  const inseree = (position: number, nombre = 1, ws = 'ws-u'): Structure => ({ type: 'lignes+', ws, position, nombre });
  const retiree = (debut: number, fin = debut, ws = 'ws-u'): Structure => ({ type: 'lignes-', ws, debut, fin });

  it.each([
    ['=Un!B2*2', '=Un!B3*2', true],
    ['=Un!B2*2', '=Un!B5*2', false],
    ['=Un!B2*2', '=Un!C3*2', false],
    ['=Un!B2*2', '=Un!B3*3', false],
    ['=Un!B2*2', '=Un!B2*2', false],
    ['=Un!B1*2', '=Un!B1*2', true],
    ['=Un!$B$2*2', '=Un!$B$3*2', true],
    ['=Un!B2*2', '=Un!$B$3*2', false],
    ['=Un!B90*2', '=Un!B91*2', true],
    ['=B2*2', '=B2*2', true],
    ['=B2*2', '=B3*2', false],
    ['=SUM(Un!B1:B3)', '=sum(Un!B1:B4)', true],
    ['=SUM(Un!B3:B1)', '=SUM(Un!B1:B4)', true],
    ['=SUM(Un!B1:B3)', '=SUM(Un!B2:B4)', false],
    ['=SUM(Un!B1:B3)', '=SUM(Un!B1:B5)', false],
    ['=SUM(Un!1:3)', '=SUM(Un!1:4)', true],
    ['=SUM(Un!B:B)', '=SUM(Un!B:B)', true],
    ['=Un!B2&"Un!B2"', '=Un!B3&"Un!B2"', true],
    ['=Un!B2&"Un!B2"', '=Un!B3&"Un!B3"', false],
    ['=Ailleurs!B3*2', '=Ailleurs!B3*2', true],
    ['=Ailleurs!B3*2', '=Ailleurs!B4*2', false],
    ['=#REF!*2', '=#REF!*2', true],
    ['=Un!B2*2', '=#REF!*2', false],
  ])('une ligne insérée en 2 : %s devient %s, %s', (avant, apres, attendu) => {
    expect(monter(inseree(1)).suit(avant, apres)).toBe(attendu);
  });

  it.each([
    ['=Un!B3*2', '=#REF!*2', true],
    ['=Un!B3*2', '=Un!#REF!*2', true],
    ['=Un!B3*2', '=Un!B2*2', false],
    ['=Un!B3*2', '=#REF!+99', false],
    ['=Un!B4*2', '=Un!B3*2', true],
    ['=SUM(Un!B1:B3)', '=SUM(Un!B1:B2)', true],
    ['=SUM(Un!B3:B5)', '=SUM(Un!B3:B4)', true],
    ['=SUM(Un!B3:B3)', '=SUM(#REF!)', true],
  ])('la ligne 3 retirée : %s devient %s, %s', (avant, apres, attendu) => {
    expect(monter(retiree(2)).suit(avant, apres)).toBe(attendu);
  });

  it.each([
    ['=SUM(Un!B2:B1048576)', '=SUM(Un!B2:B1048576)', '=SUM(Un!B2:B1048576)'],
    ['=SUM(Un!$B$2:$B$1048576)', '=SUM(Un!$B$2:$B$1048576)', '=SUM(Un!$B$2:$B$1048576)'],
    ['=SUM(Un!B1048570:B1048576)', '=SUM(Un!B1048571:B1048576)', '=SUM(Un!B1048569:B1048576)'],
    ['=SUM(Un!B1048570:B1048575)', '=SUM(Un!B1048571:B1048576)', '=SUM(Un!B1048569:B1048574)'],
    ['=SUM(Un!B2:XFD2)', '=SUM(Un!B2:XFD2)', '=SUM(Un!B2:XFD2)'],
    ['=Un!B1048576', '=#REF!', '=Un!B1048575:B1048576'],
  ])('au bout de la feuille, comme le moteur : %s', (avant, inseree4, retiree4) => {
    for (const [geste, apres] of [
      [inseree(3), inseree4],
      [retiree(3), retiree4],
    ] as const) {
      expect(monter(geste).suit(avant, apres)).toBe(true);
      expect(monter(geste).differe(avant)).toBe(avant !== apres);
    }
  });

  it('au bout de la feuille, une colonne ajoutée laisse la dernière', () => {
    const { suit, differe } = monter({ type: 'colonnes+', ws: 'ws-u', position: 1, nombre: 1 });
    expect(suit('=SUM(Un!B2:XFD2)', '=SUM(Un!C2:XFD2)')).toBe(true);
    expect(differe('=SUM(Un!A2:XFD2)')).toBe(false);
    expect(suit('=Un!XFD2', '=#REF!')).toBe(true);
  });

  it('suit les gestes l’un après l’autre, chacun dans sa feuille', () => {
    expect(monter(inseree(0, 3), retiree(1)).suit('=Un!B1*2', '=Un!B3*2')).toBe(true);
    expect(monter(retiree(1), inseree(0, 3)).suit('=Un!B2*2', '=#REF!*2')).toBe(true);
    expect(monter(inseree(0, 1, 'ws-d')).suit('=Un!B1*B1', '=Un!B1*B2')).toBe(true);
    const colonnes = monter({ type: 'colonnes+', ws: 'ws-u', position: 0, nombre: 1 });
    expect(colonnes.suit('=SUM(Un!A:B)', '=SUM(Un!B:C)')).toBe(true);
    expect(colonnes.suit('=SUM(Un!A:B)', '=SUM(Un!A:C)')).toBe(false);
    expect(monter({ type: 'colonnes-', ws: 'ws-u', debut: 0, fin: 1 }).suit('=Un!D4', '=Un!B4')).toBe(true);
  });

  it.each([
    ['=Un!B3*2', true],
    ['=SUM(Un!B1:B3)', true],
    ['=SUM(Un!B3:B5)', true],
    ['=SUM(Un!B1:B5)', false],
    ['=Un!B2+Un!B4', false],
    ['=SUM(Un!B:B)', false],
    ['=B3', false],
    ['="Un!B3"', false],
    ['=#REF!*2', false],
    ['=Ailleurs!B3', false],
  ])('la ligne 3 retirée puis rendue : %s, restée la même ici, diffère ailleurs, %s', (formule, attendu) => {
    expect(monter(retiree(2), inseree(2)).differe(formule)).toBe(attendu);
  });

  it('diffère ailleurs : retapée après une ligne ajoutée, ou dans une feuille retirée puis rendue', () => {
    expect(monter(inseree(1)).differe('=Un!B2')).toBe(true);
    expect(monter(inseree(1)).differe('=Un!B1')).toBe(false);
    const { feuilles, differe } = monter();
    feuilles.shift();
    feuilles.push(feuille('u2', 'Un'));
    expect(differe('=Un!B2')).toBe(true);
    expect(differe('=B2')).toBe(false);
  });

  it('reconnaît une plage qui n’a gagné que des lignes ajoutées', () => {
    const [un, deux] = [feuille('u', 'Un'), feuille('d', 'Deux')];
    // Une ligne vient d'être ajoutée en ligne 4 de « Un » : retirée, il reste ce que la formule lisait.
    const sans = new Reecriture([un, deux], [{ type: 'lignes-', ws: 'ws-u', debut: 3, fin: 3 }]);
    const memes = (avant: string, apres: string, ici = 'u') => sans.memesCases(avant, apres, ici);
    expect(memes('=SUM(A1:A3)', '=SUM(A1:A4)')).toBe(true);
    expect(memes('=SUM(Un!A1:A3)*2', '=SUM(Un!A1:A4)*2', 'd')).toBe(true);
    expect(memes('=SUM(A1:A3)', '=SUM(A1:A5)')).toBe(false);
    expect(memes('=SUM(A1:A3)', '=SUM(A1:A4)', 'd')).toBe(false);
    expect(memes('=SUM(A1:A3)*2', '=SUM(A1:A4)*3')).toBe(false);
    expect(memes('=A3', '=A5')).toBe(false);
    // Elle ne lit que la ligne ajoutée : rien ne dit d'où elle vient.
    expect(memes('=A4', '=A4')).toBe(false);
  });

  it('suit un nom de feuille, et la feuille qu’il désigne', () => {
    const { un, deux, suit } = monter();
    [un.nom, deux.nom] = ['Deux', "L'été"];
    expect(suit('=Un!B2*2', '=Deux!B2*2')).toBe(true);
    expect(suit('=Un!B2*2', "='L''été'!B2*2")).toBe(false);
    expect(suit('=Un!B2*2', '=Deux!B4*2')).toBe(false);
  });

  it('perd les cases d’une feuille retirée', () => {
    const { feuilles, suit } = monter();
    feuilles.shift();
    expect(suit('=Un!B2*2', '=#REF!*2')).toBe(true);
    expect(suit('=Un!B2*2', '=Un!B2*2')).toBe(false);
    expect(suit('=B2*2', '=B2*2')).toBe(true);
  });
});

describe('erreurs dues à une cause que Grolot connaît', () => {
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
    const perdue = erreursDues([un, deux], '#REF!', (_, __, formule) => aPerduSesCases(formule));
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
    ombre.rendreLesErreursDues();
    expect([...un.tenus.keys()]).toEqual([cases[2][0]]);
    expect(cases.map(([id]) => un.cellules.get(id)?.v)).toEqual(['8', '8', '#REF!']);
    expect([...ombre.recalculees]).toEqual(['ws-u']);
    const [avec] = [new Ombre()];
    avec.feuilles.push(un);
    avec.rendreLesErreursDues();
    expect(avec.recalculees.size).toBe(0);
  });

  it('une somme qui lit un nom inconnu que Grolot garde aussi en erreur, et pas une formule qu’il sait calculée', () => {
    const [ombre, un, deux] = [new Ombre(), feuille('u', 'Un', 6, 2), feuille('d', 'Deux', 2, 1)];
    ombre.feuilles.push(un, deux);
    const poser = (ou: FeuilleOmbre, l: number, c: number, f: string, tenue = true) => {
      const id = ident(ou.lignes[l], ou.colonnes[c]);
      ou.cellules.set(id, { t: 'e', v: '#NAME?', f });
      if (tenue) ou.tenus.set(id, { t: 'n', v: '8' });
    };
    // Tapée ailleurs : Grolot a reçu son erreur. Au-dessous, une fonction que ce poste seul ne connaît pas.
    poser(un, 0, 0, '=TOTO(1)', false);
    poser(un, 1, 0, '=DUFICHIER(1)');
    poser(un, 0, 1, '=SUM(A1:A3)');
    poser(un, 1, 1, '=A2*2');
    poser(un, 2, 1, '=B1+B2');
    poser(deux, 0, 0, '=Un!B3');
    poser(deux, 1, 0, '=Un!B2');
    ombre.rendreLesErreursDues();
    expect([...un.tenus.keys(), ...deux.tenus.keys()]).toEqual(['u-l1|u-c0', 'u-l1|u-c1', 'd-l1|d-c0']);
    expect([...ombre.recalculees]).toEqual(['ws-u', 'ws-d']);
  });

  it('cherche une cause une fois par feuille, même entre des milliers de formules que ce poste ne connaît pas', () => {
    const grande = feuille('g', 'Grande', 20_000, 2);
    for (const ligne of grande.lignes)
      grande.cellules.set(ident(ligne, 'g-c0'), { t: 'e', v: '#NAME?', f: '=DUFICHIER(B1:B20000)' });
    let lues = 0;
    const due = erreursDues([grande], '#NAME?', () => Boolean((lues += 1) && false));
    expect(grande.lignes.some((ligne) => due(grande, ident(ligne, 'g-c0')))).toBe(false);
    expect(lues).toBe(20_000);
  });
});
