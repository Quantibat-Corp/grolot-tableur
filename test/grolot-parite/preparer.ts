// Avant chaque run : AO de test local, étude du banc supprimée puis recréée. Aucune pièce existante n'est ouverte.
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { etudeNeuve, lotDeTest } from './lib/api';
import { env, verifierLocal } from './lib/env';

export default async function preparer(): Promise<void> {
  verifierLocal();
  const lot = lotDeTest();
  const etude = await etudeNeuve(lot);
  mkdirSync(env.travail(), { recursive: true });
  writeFileSync(join(env.travail(), 'etat.json'), `${JSON.stringify({ lot, etude, debut: new Date().toISOString() }, null, 2)}\n`);
  console.log(`Banc de parité : étude de test ${etude} recréée.`);
}
