import { describe, expect, it } from 'vitest';
import { sansNoms } from '../../lib/grolot/noms-definis';

const PLACE = { r1: 4, c1: 1, r2: 4, c2: 1 };
const plage = (texte: string) => ({ getRange: () => texte, texte });
const nombre = (value: number) => ({ value, texte: String(value) });

/** Formule analysée factice : ses éléments, et leur texte bout à bout. */
const formule = (...outStack: any[]) => ({
  outStack,
  clone: () => formule(...outStack),
  assemble(this: any) {
    return this.outStack.map(({ texte }: any) => texte).join('');
  },
});
const nom = (texte: string, cible: unknown, elements = 1) => ({
  texte,
  getDefName: () => (cible ? { parsedRef: { outStack: Array(elements).fill(cible) } } : null),
  toRef: () => cible,
});
const colonneDuTableau = {
  texte: 'Ouvrages[@Total]',
  tableName: 'Ouvrages',
  toRef: (place: typeof PLACE, enCases: boolean) => plage(enCases ? `$D${place.r1 + 1}` : ''),
};
const plus = { texte: '+' };

describe('noms définis et tableaux Excel dans une formule', () => {
  it('ne dit rien d’une formule qui n’en cite pas', () => {
    expect(sansNoms(formule(plage('A1'), plus, nombre(2)), PLACE)).toBeUndefined();
    expect(sansNoms(null, PLACE)).toBeUndefined();
  });

  it('écrit les cases d’un nom, le nombre d’un taux et la ligne du tableau', () => {
    const lue = formule(
      nom('Surfaces', plage('Relevé!$C$2:$C$5')),
      plus,
      nom('Taux', nombre(0.2)),
      plus,
      colonneDuTableau,
    );
    expect(sansNoms(lue, PLACE)).toBe('Relevé!$C$2:$C$5+0.2+$D5');
    expect(lue.outStack[0].texte).toBe('Surfaces');
  });

  it('garde un nom inconnu, un nom calculé et un nom en erreur', () => {
    const lue = formule(
      nom('Absent', null),
      plus,
      nom('Dynamique', plage('A1:A9'), 4),
      plus,
      nom('Perdue', { texte: '#REF!' }),
    );
    expect(sansNoms(lue, PLACE)).toBe('Absent+Dynamique+Perdue');
  });
});
