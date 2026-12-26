import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { empreintePaquet, FICHIER_PREUVE, refusDePreuve } from '../../bin/lib/preuve-parite.mjs';

let dossier = '';
const paquet = () => {
  dossier = mkdtempSync(join(tmpdir(), 'paquet-'));
  writeFileSync(join(dossier, 'editor.html'), '<html></html>');
  return dossier;
};
const prouver = (d: string, statut = 'reussi') =>
  writeFileSync(
    join(d, FICHIER_PREUVE),
    JSON.stringify({ statut, empreinte: empreintePaquet(d), bilan: { echecs: 1 } }),
  );

afterEach(() => rmSync(dossier, { recursive: true, force: true }));

describe('preuve de parité du paquet Grolot', () => {
  it('refuse un paquet sans preuve', () => {
    expect(refusDePreuve(paquet())).toMatch(/aucune preuve/);
  });

  it('accepte un paquet prouvé, la preuve n’entrant pas dans l’empreinte', () => {
    const d = paquet();
    prouver(d);
    expect(refusDePreuve(d)).toBeNull();
  });

  it('refuse un paquet modifié après le banc', () => {
    const d = paquet();
    prouver(d);
    writeFileSync(join(d, 'editor.html'), '<html>autre</html>');
    expect(refusDePreuve(d)).toMatch(/a changé/);
  });

  it('refuse un banc en échec', () => {
    const d = paquet();
    prouver(d, 'echec');
    expect(refusDePreuve(d)).toMatch(/échoué/);
  });
});
