// Réglages du banc de parité, lus dans l'environnement. Tout est local : l'API, la base et le compte e2e.
import { existsSync, readFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const racine = resolve(dirname(fileURLToPath(import.meta.url)), '../../..');

function requis(nom: string): string {
  const valeur = process.env[nom];
  if (!valeur) throw new Error(`Banc de parité : ${nom} manquant (voir docs/grolot/parite-tableur.md).`);
  return valeur;
}

export const env = {
  racine,
  /** Webapp Grolot dont l'app de bureau est construite en local (dist/electron, dist/desktop). */
  webapp: () => resolve(requis('GROLOT_WEBAPP_DIR')),
  /** Worktree de l'API locale, pour créer l'AO de test avec manage.py. */
  apiDir: () => resolve(requis('GROLOT_API_DIR')),
  apiBase: () => process.env.GROLOT_API_DATABASE ?? 'grolot_vias_bureau',
  apiUrl: () => (process.env.GROLOT_API_URL ?? 'http://127.0.0.1:8000').replace(/\/$/, ''),
  /** Paquet du tableur essayé : dist-grolot par défaut, celui que la publication archive. */
  tableur: () => resolve(process.env.GROLOT_TABLEUR_DIR ?? join(racine, 'dist-grolot')),
  /** Dossier de travail du banc : app, profil, état du run, fichiers enregistrés. */
  travail: () => resolve(process.env.GROLOT_PARITE_DIR ?? join(racine, '.artifacts/grolot-parite')),
  /** Lot de l'AO de test propre au dossier de travail : « 1 » pour le dossier par défaut, sinon la fin de son nom (20 caractères au plus, la taille du numéro de lot). */
  lot: () => {
    const dossier = basename(env.travail());
    return dossier === 'grolot-parite' ? '1' : dossier.replace(/[^\w-]/g, '').slice(-20) || '1';
  },
};

/** Identifiants du compte e2e local, lus dans deux fichiers (email, password) ; jamais affichés. */
export function identifiants(): { email: string; password: string } {
  const dossier = resolve(requis('GROLOT_E2E_IDENTIFIANTS'));
  const lire = (nom: string) => {
    const chemin = join(dossier, nom);
    if (!existsSync(chemin)) throw new Error(`Banc de parité : ${chemin} introuvable.`);
    return readFileSync(chemin, 'utf8').trim();
  };
  return { email: lire('email'), password: lire('password') };
}

export function verifierLocal(): void {
  const url = new URL(env.apiUrl());
  if (!['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname))
    throw new Error(`Banc de parité : API locale seulement, ${url.host} refusé.`);
}
