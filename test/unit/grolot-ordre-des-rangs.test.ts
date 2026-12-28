import { describe, expect, it } from 'vitest';
import { OrdreDesRangs } from '../../lib/grolot/ordre-des-rangs';

const neuves = () => undefined;

describe('ordre des lignes, retirées comprises', () => {
  it('inconnu tant que rien n’a changé, il part ensuite des lignes montrées', () => {
    const ordre = new OrdreDesRangs();
    ordre.ajouter('f', 'lignes', ['x'], 'b', neuves);
    expect(ordre.rangsDe('f', 'lignes', ['a'])).toBeUndefined();
    ordre.tenir('f', 'lignes', ['a', 'b', 'c']);
    ordre.tenir('f', 'lignes', ['c']);
    expect(ordre.rangsDe('f', 'lignes', ['a', 'c'])).toEqual([0, 2]);
    expect(ordre.rangsDe('f', 'colonnes', ['a'])).toBeUndefined();
    expect(ordre.rangsDe('f', 'lignes', ['a', 'inconnue'])).toBeUndefined();
    expect(ordre.rangsDe('f', 'lignes', [])).toBeUndefined();
  });

  it('une ligne neuve se place juste avant celle qui la suit, sous les lignes retirées à cet endroit', () => {
    const ordre = new OrdreDesRangs();
    ordre.tenir('f', 'lignes', ['a', 'b', 'c']);
    // `b` a été retirée : la feuille montre `a` puis `c`.
    ordre.ajouter('f', 'lignes', ['x', 'y'], 'c', neuves);
    ordre.ajouter('f', 'lignes', ['z'], undefined, neuves);
    expect(ordre.rangsDe('f', 'lignes', ['a', 'b', 'x', 'y', 'c', 'z'])).toEqual([0, 1, 2, 3, 4, 5]);
  });

  it('une ligne rendue sous un autre identifiant reprend sa place, même rendue deux fois', () => {
    const ordre = new OrdreDesRangs();
    ordre.tenir('f', 'lignes', ['a', 'b', 'c']);
    ordre.ajouter('f', 'lignes', ['b2'], 'c', (id) => ({ b2: 'b' })[id]);
    ordre.ajouter('f', 'lignes', ['b3'], 'c', (id) => ({ b3: 'b2' })[id]);
    expect(ordre.rangsDe('f', 'lignes', ['b', 'b2', 'b3', 'c'])).toEqual([1, 1, 1, 2]);
    // Retirée avant l'ouverture : personne ne sait où elle était.
    ordre.ajouter('f', 'lignes', ['d2'], 'b', (id) => ({ d2: 'd' })[id]);
    expect(ordre.rangsDe('f', 'lignes', ['d2', 'b'])).toEqual([1, 2]);
    ordre.vider();
    expect(ordre.rangsDe('f', 'lignes', ['a'])).toBeUndefined();
  });
});
