import { describe, expect, it } from 'vitest';
import { nommerLesFeuillesCitees, nomNumerote, renommages } from '../../lib/grolot/noms';
import { feuilleVide, type Operation } from '../../lib/grolot/ombre';

const feuilles = (...noms: string[]) => noms.map((nom) => feuilleVide(`id-${nom}`, `ws-${nom}`, nom));

/** Joue les renommages comme Grolot : un nom encore porté est refusé. */
function enregistrer(noms: string[], montres: string[]) {
  const copie = feuilles(...noms);
  const enregistres = new Map(copie.map(({ id, nom }) => [id, nom]));
  const ops = renommages(copie, new Map(copie.map(({ wsId }, rang) => [wsId, montres[rang]])));
  for (const { feuille, nom } of ops) {
    for (const [id, porte] of enregistres)
      if (id !== feuille) expect(porte.toLowerCase(), `« ${nom} » encore porté`).not.toBe(nom.toLowerCase());
    enregistres.set(feuille, nom);
  }
  expect([...enregistres.values()]).toEqual(montres);
  expect(copie.map(({ nom }) => nom)).toEqual(montres);
  return ops.length;
}

describe('renommages', () => {
  it('libère un nom avant de le donner, dans les deux sens', () => {
    expect(enregistrer(['Un', 'Deux'], ['Deux', 'Trois'])).toBe(2);
    expect(enregistrer(['Un', 'Deux'], ['Trois', 'Un'])).toBe(2);
    expect(enregistrer(['Un', 'Deux', 'Trois'], ['Deux', 'Trois', 'Quatre'])).toBe(3);
  });

  it('passe par un nom provisoire quand des feuilles échangent leurs noms', () => {
    expect(enregistrer(['Un', 'Deux'], ['Deux', 'Un'])).toBe(3);
    expect(enregistrer(['Un', 'Deux', 'Trois'], ['deux', 'TROIS', 'un'])).toBe(4);
    const long = ['a'.repeat(31), 'b'.repeat(31)];
    expect(enregistrer(long, [...long].reverse())).toBe(3);
  });

  it('ne coupe pas un emoji en deux', () => {
    expect(nomNumerote(`${'a'.repeat(26)}😀suite`, () => false)).toBe(`${'a'.repeat(26)} (2)`);
    expect(nomNumerote(`${'a'.repeat(25)}😀suite`, () => false)).toBe(`${'a'.repeat(25)}😀 (2)`);
  });

  it('change la casse seule et ne touche pas aux autres feuilles', () => {
    expect(enregistrer(['Un', 'Deux'], ['UN', 'Deux'])).toBe(1);
    expect(enregistrer(['Un', 'Deux'], ['Un', 'Deux'])).toBe(0);
    expect(renommages(feuilles('Un'), new Map())).toEqual([]);
  });
});

describe('nommerLesFeuillesCitees', () => {
  const citees = (f: string, ...noms: string[]) => {
    const op: Operation = { op: 'cellules.ecrire', feuille: 'x', cellules: [{ l: 'l', c: 'c', t: 'n', v: '1', f }] };
    nommerLesFeuillesCitees([op], feuilles(...noms));
    return op.noms;
  };

  it('dit la feuille de chaque nom cité, sans tenir compte de la casse', () => {
    expect(citees("=Trois!B2+'Trois (2)'!B2", 'Trois', 'Trois (2)', 'Autre')).toEqual({
      Trois: 'id-Trois',
      'Trois (2)': 'id-Trois (2)',
    });
    expect(citees("='l''annexe'!B2", "L'annexe")).toEqual({ "L'annexe": "id-L'annexe" });
  });

  it('ne dit rien sans feuille citée', () => {
    expect(citees('=B2+1', 'Trois')).toBeUndefined();
    expect(citees('=Absente!B2', 'Trois')).toBeUndefined();
    const nom: Operation = { op: 'feuille.modifier', feuille: 'x', nom: 'Trois' };
    nommerLesFeuillesCitees(
      [nom, { op: 'cellules.ecrire', cellules: [{ l: 'l', c: 'c', v: 'Trois!' }] }],
      feuilles('Trois'),
    );
    expect(nom.noms).toBeUndefined();
  });
});
