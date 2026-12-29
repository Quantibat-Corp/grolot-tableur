import { describe, expect, it } from 'vitest';
import { AllersRetours, type Suivie } from '../../lib/grolot/allers-retours';
import type { Texte } from '../../lib/grolot/gestes-suivis';

/** Une demande qui change ces lignes : chaque formule y prend le texte donné. */
function demande(allers: AllersRetours, rangs: string[], recrites: [Texte, string][]): void {
  const suivies = new Map<Texte, Suivie>();
  for (const [texte, apres] of recrites) {
    suivies.set(texte, { avant: texte.formula!, apres });
    texte.formula = apres;
  }
  allers.noter(rangs, suivies);
}

describe('lignes retirées ailleurs, puis rendues', () => {
  it('rend aux formules le texte qu’elles avaient', () => {
    const [allers, texte] = [new AllersRetours(), { formula: 'SUM(A3:A4)' }];
    demande(allers, ['l3'], [[texte, 'SUM(A3:A3)']]);
    demande(allers, ['l3'], [[texte, 'SUM(A4:A4)']]);
    expect(texte.formula).toBe('SUM(A3:A4)');
  });

  it('les retrouve en plusieurs fois, dans n’importe quel ordre', () => {
    const [allers, texte] = [new AllersRetours(), { formula: 'SUM(A3:A4)' }];
    demande(allers, ['l3'], [[texte, 'SUM(A3:A3)']]);
    demande(allers, ['l4'], [[texte, 'SUM(#REF!)']]);
    demande(allers, ['l3'], [[texte, 'SUM(#REF!)']]);
    expect(texte.formula).toBe('SUM(#REF!)');
    demande(allers, ['l4'], [[texte, 'SUM(#REF!)']]);
    expect(texte.formula).toBe('SUM(A3:A4)');
  });

  it('laisse une formule écrite ou changée entre le retrait et le retour', () => {
    const [allers, changee, neuve] = [new AllersRetours(), { formula: 'A3' }, { formula: 'A4' }];
    demande(allers, ['l3'], [[changee, '#REF!']]);
    changee.formula = 'A9';
    demande(
      allers,
      ['l3'],
      [
        [changee, 'A10'],
        [neuve, 'A5'],
      ],
    );
    expect([changee.formula, neuve.formula]).toEqual(['A10', 'A5']);
  });

  it('ne rend rien tant qu’une ligne ajoutée reste', () => {
    const [allers, texte] = [new AllersRetours(), { formula: 'A3' }];
    demande(allers, ['l3'], [[texte, '#REF!']]);
    demande(allers, ['neuve'], [[texte, '#REF!']]);
    demande(allers, ['l3'], [[texte, '#REF!']]);
    expect(texte.formula).toBe('#REF!');
    demande(allers, ['neuve'], [[texte, '#REF!']]);
    expect(texte.formula).toBe('A3');
  });
});
