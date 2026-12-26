#!/usr/bin/env node
/**
 * Banc de parité du tableur Grolot sur un paquet (dist-grolot par défaut) : lance la suite Playwright Electron
 * (playwright.grolot-parite.config.ts) dans l'app de bureau, puis écrit la preuve `grolot-parite.json` dans le
 * paquet si tout passe. Un échec, ou un écart connu qui se met à passer, retire la preuve : la publication refuse
 * alors le paquet (bin/publier-grolot.mjs).
 *
 * Usage : node bin/parite-grolot.mjs [dist-grolot] [-- arguments de playwright]
 * Variables : GROLOT_WEBAPP_DIR, GROLOT_API_DIR, GROLOT_E2E_IDENTIFIANTS (docs/grolot/parite-tableur.md).
 */
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { empreintePaquet, FICHIER_PREUVE } from './lib/preuve-parite.mjs';

const separateur = process.argv.indexOf('--');
const positionnels = separateur < 0 ? process.argv.slice(2) : process.argv.slice(2, separateur);
const transmis = separateur < 0 ? [] : process.argv.slice(separateur + 1);
const paquet = resolve(positionnels[0] || 'dist-grolot');

if (!existsSync(join(paquet, 'editor.html'))) {
  console.error(`${paquet}/editor.html introuvable : node bin/build-grolot.mjs d'abord.`);
  process.exit(1);
}
// GROLOT_API_DIR sert à créer l'AO de test ; un lot donné (GROLOT_PARITE_LOT_ID) s'en passe.
const requises = [
  'GROLOT_WEBAPP_DIR',
  'GROLOT_E2E_IDENTIFIANTS',
  ...(process.env.GROLOT_PARITE_LOT_ID ? [] : ['GROLOT_API_DIR']),
];
for (const nom of requises) {
  if (!process.env[nom]) {
    console.error(`${nom} manquant : voir docs/grolot/parite-tableur.md.`);
    process.exit(1);
  }
}

rmSync(join(paquet, FICHIER_PREUVE), { force: true });
const empreinte = empreintePaquet(paquet);
const run = spawnSync('npx', ['playwright', 'test', '-c', 'playwright.grolot-parite.config.ts', ...transmis], {
  stdio: 'inherit',
  env: { ...process.env, GROLOT_TABLEUR_DIR: paquet },
  // Sous Windows, npx est un script .cmd : il ne se lance qu'à travers le shell.
  shell: process.platform === 'win32',
});

const rapport = resolve(process.env.GROLOT_PARITE_DIR ?? '.artifacts/grolot-parite', 'rapport.json');
const stats = existsSync(rapport) ? JSON.parse(readFileSync(rapport, 'utf8')).stats : null;
const bilan = stats
  ? {
      conformes: stats.expected,
      ecartsConnus: 0,
      echecs: stats.unexpected,
      ignores: stats.skipped,
      instables: stats.flaky,
    }
  : null;
if (stats && existsSync(rapport)) {
  // Les écarts connus (test.fail) comptent parmi les attendus : on les dénombre par leur annotation.
  const compter = (suites) =>
    suites.reduce(
      (n, s) =>
        n +
        compter(s.suites ?? []) +
        (s.specs ?? []).reduce(
          (m, spec) => m + spec.tests.filter((t) => t.annotations?.some((a) => a.type === 'écart')).length,
          0,
        ),
      0,
    );
  bilan.ecartsConnus = compter(JSON.parse(readFileSync(rapport, 'utf8')).suites ?? []);
  bilan.conformes -= bilan.ecartsConnus;
}
const filtre = transmis.length > 0;
const reussi = run.status === 0 && bilan && bilan.echecs === 0 && !filtre;
let commit = null;
try {
  commit = execFileSync('git', ['rev-parse', 'HEAD']).toString().trim();
} catch {}
if (reussi) {
  writeFileSync(
    join(paquet, FICHIER_PREUVE),
    `${JSON.stringify({ statut: 'reussi', empreinte, commit, date: new Date().toISOString(), bilan }, null, 2)}\n`,
  );
  console.log(`Banc de parité réussi : preuve écrite dans ${join(paquet, FICHIER_PREUVE)}.`);
} else {
  if (filtre) console.error('Run filtré : aucune preuve écrite (la publication exige la suite complète).');
  console.error(
    `Banc de parité en échec : ${bilan ? `${bilan.echecs} échec(s)` : 'pas de rapport'}. Pas de preuve, pas de publication.`,
  );
  process.exit(1);
}
