import { describe, expect, it } from 'vitest';
import { Ecritures } from '../../lib/grolot/ecritures';

describe('Ecritures', () => {
  it('joue les écritures une par une, une erreur ne retient pas la suivante', async () => {
    const ecritures = new Ecritures();
    const ordre: string[] = [];
    const ecrire = (nom: string, erreur = false) =>
      ecritures.aSonTour(async () => {
        ordre.push(`${nom} commence`);
        await Promise.resolve();
        ordre.push(`${nom} finit`);
        if (erreur) throw new Error(nom);
      });
    const premiere = ecrire('a', true);
    const seconde = ecrire('b');
    await expect(premiere).rejects.toThrow('a');
    await seconde;
    expect(ordre).toEqual(['a commence', 'a finit', 'b commence', 'b finit']);
  });

  it('compte les silences, même quand une écriture échoue', async () => {
    const ecritures = new Ecritures();
    let finir = () => {};
    const longue = ecritures.enSilence(() => new Promise<void>((fin) => (finir = fin)));
    await expect(ecritures.enSilence(() => Promise.reject(new Error('refus')))).rejects.toThrow('refus');
    expect(ecritures.silences).toBe(1);
    finir();
    await longue;
    expect(ecritures.silences).toBe(0);
  });
});
