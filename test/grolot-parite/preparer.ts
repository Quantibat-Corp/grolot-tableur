// Avant chaque run : AO de test local, étude du banc supprimée puis recréée avec une ligne de métré. Aucune pièce existante n'est ouverte.
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { etudeNeuve, ligneDeMetre, lotDeTest } from './lib/api';
import { env, verifierLocal } from './lib/env';

export default async function preparer(): Promise<void> {
  verifierLocal();
  const lot = lotDeTest();
  const etude = await etudeNeuve(lot);
  await ligneDeMetre(etude);
  mkdirSync(env.travail(), { recursive: true });
  writeFileSync(
    join(env.travail(), 'etat.json'),
    `${JSON.stringify({ lot, etude, debut: new Date().toISOString() }, null, 2)}\n`,
  );
  console.log(`Banc de parité : étude de test ${etude} recréée.`);
}
