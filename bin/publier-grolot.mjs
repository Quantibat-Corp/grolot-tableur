#!/usr/bin/env node
/**
 * Publication d'une version du tableur pour l'app de bureau Grolot, verrouillée par le banc de parité.
 *
 *   1. node bin/build-grolot.mjs        paquet dist-grolot tiré de dist/ (pnpm run build avant)
 *   2. node bin/parite-grolot.mjs       suite complète dans l'app de bureau, preuve écrite dans le paquet
 *   3. archive grolot-tableur-<version>.tar.gz, seulement si la preuve correspond au paquet
 *   4. avec --publier : gh release create v<version> sur Quantibat-Corp/grolot-tableur
 *
 * Usage : node bin/publier-grolot.mjs <version> [--sans-build] [--publier] [--notes <texte>]
 * Sans --publier, l'archive est produite et la commande de publication affichée, rien n'est envoyé.
 */
import { createHash } from 'node:crypto';
import { execFileSync, spawnSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { refusDePreuve } from './lib/preuve-parite.mjs';

const args = process.argv.slice(2);
const version = args.find((a) => /^\d+\.\d+\.\d+$/.test(a));
if (!version) {
  console.error('Usage : node bin/publier-grolot.mjs <version> [--sans-build] [--publier] [--notes <texte>]');
  process.exit(1);
}
const option = (nom) => args.includes(nom);
const notes = args.includes('--notes') ? args[args.indexOf('--notes') + 1] : `Tableur ${version}`;
const paquet = 'dist-grolot';

const etape = (commande, parametres) => {
  const run = spawnSync(commande, parametres, { stdio: 'inherit' });
  if (run.status !== 0) {
    console.error(`Publication arrêtée : ${commande} ${parametres.join(' ')} a échoué.`);
    process.exit(1);
  }
};

if (!option('--sans-build')) etape('node', ['bin/build-grolot.mjs', 'dist', paquet]);
etape('node', ['bin/parite-grolot.mjs', paquet]);

const refus = refusDePreuve(paquet);
if (refus) {
  console.error(`Publication refusée : ${refus}`);
  process.exit(1);
}
const archive = `grolot-tableur-${version}.tar.gz`;
execFileSync('tar', ['czf', archive, '-C', paquet, '.']);
const sha256 = createHash('sha256').update(readFileSync(archive)).digest('hex');
console.log(`${archive} : sha256 ${sha256}`);
const publication = [
  'release',
  'create',
  `v${version}`,
  archive,
  '-R',
  'Quantibat-Corp/grolot-tableur',
  '-t',
  `Tableur ${version}`,
  '-n',
  notes,
];
if (option('--publier')) etape('gh', publication);
else console.log(`Pour publier : gh ${publication.map((p) => (/\s/.test(p) ? JSON.stringify(p) : p)).join(' ')}`);
