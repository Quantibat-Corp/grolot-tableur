import { describe, expect, it } from 'vitest';
import { installerFormulesVolatiles, nePlusEcouter } from '../../lib/grolot/formules-volatiles';

/** Moteur réduit : il écoute à part les formules marquées, et n'oublie que celles qui le sont encore. */
function moteur() {
  const ecoutees = new Set<object>();
  const dependencyFormulas = {
    startListeningVolatile: (formule: object) => ecoutees.add(formule),
    endListeningVolatile: (formule: object) => ecoutees.delete(formule),
  };
  class parserFormula {
    isInDependencies = false;
    wb = { dependencyFormulas };
    constructor(
      public outStack: ({ ca?: boolean } | null)[],
      public ca = false,
    ) {}
    buildDependencies() {
      if (this.isInDependencies) return 'déjà';
      this.isInDependencies = true;
      if (this.ca) dependencyFormulas.startListeningVolatile(this);
      return 'fait';
    }
    removeDependencies() {
      if (this.isInDependencies && this.ca) dependencyFormulas.endListeningVolatile(this);
      this.isInDependencies = false;
      return 'retirée';
    }
  }
  return { win: { AscCommonExcel: { parserFormula } }, parserFormula, ecoutees, dependencyFormulas };
}
const VOLATILE = [null, { ca: true }];
const SIMPLE = [null, {}];

describe('écoute des formules volatiles', () => {
  it('une formule volatile qui a perdu sa marque reste écoutée, et ne l’est plus une fois effacée', () => {
    const { win, parserFormula, ecoutees } = moteur();
    expect(installerFormulesVolatiles(win) && installerFormulesVolatiles(win)).toBe(true);
    for (const marquee of [true, false]) {
      const formule = new parserFormula(VOLATILE, marquee);
      expect([formule.buildDependencies(), ecoutees.has(formule)]).toEqual(['fait', true]);
      formule.ca = false; // le moteur la retire à chaque calcul d'une formule dynamique
      expect([formule.removeDependencies(), ecoutees.size]).toEqual(['retirée', 0]);
    }
  });

  it('une formule qui ne l’est pas n’est jamais écoutée', () => {
    const { win, parserFormula, ecoutees } = moteur();
    installerFormulesVolatiles(win);
    const formule = new parserFormula(SIMPLE);
    formule.buildDependencies();
    expect(ecoutees.size).toBe(0);
  });

  it('libérée, une formule gênée n’est plus écoutée, sauf si elle est volatile', () => {
    const { win, parserFormula, ecoutees, dependencyFormulas } = moteur();
    installerFormulesVolatiles(win);
    const [genee, volatile] = [new parserFormula(SIMPLE, true), new parserFormula(VOLATILE, true)];
    for (const formule of [genee, volatile]) formule.buildDependencies();
    for (const formule of [genee, volatile]) nePlusEcouter(dependencyFormulas, formule);
    expect([...ecoutees]).toEqual([volatile]);
  });

  it('sans les fonctions du moteur qu’il corrige, il ne change rien', () => {
    expect([installerFormulesVolatiles({}), installerFormulesVolatiles(null)]).toEqual([false, false]);
  });
});
