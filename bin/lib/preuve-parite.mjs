/**
 * Preuve de parité d'un paquet du tableur Grolot : le banc (test/grolot-parite) a tourné sur ce contenu exact.
 *
 * `grolot-parite.json`, posé dans le paquet après un run réussi, porte l'empreinte du paquet (tous ses fichiers
 * sauf la preuve elle-même), le commit et le bilan du run. L'archive d'une version n'est produite que si la preuve
 * existe et que l'empreinte recalculée lui correspond : un paquet reconstruit ou modifié après le banc est refusé.
 */
import { createHash } from 'node:crypto';
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative, sep } from 'node:path';

export const FICHIER_PREUVE = 'grolot-parite.json';

/** Empreinte sha256 du contenu d'un paquet : chemins triés et contenus, preuve exclue. */
export function empreintePaquet(dossier) {
  const fichiers = [];
  const parcourir = (courant) => {
    for (const entree of readdirSync(courant)) {
      const chemin = join(courant, entree);
      if (statSync(chemin).isDirectory()) parcourir(chemin);
      else fichiers.push(relative(dossier, chemin).split(sep).join('/'));
    }
  };
  parcourir(dossier);
  const total = createHash('sha256');
  for (const fichier of fichiers.filter((f) => f !== FICHIER_PREUVE).sort()) {
    total.update(`${fichier}\0`);
    total.update(
      createHash('sha256')
        .update(readFileSync(join(dossier, fichier)))
        .digest('hex'),
    );
    total.update('\n');
  }
  return total.digest('hex');
}

/** Lit et vérifie la preuve d'un paquet ; renvoie la raison d'un refus, ou null si le paquet est prouvé. */
export function refusDePreuve(dossier) {
  const chemin = join(dossier, FICHIER_PREUVE);
  if (!existsSync(chemin)) return `aucune preuve de parité dans ${dossier} : lancer node bin/parite-grolot.mjs.`;
  let preuve;
  try {
    preuve = JSON.parse(readFileSync(chemin, 'utf8'));
  } catch {
    return `${chemin} illisible.`;
  }
  if (preuve.statut !== 'reussi') return `le dernier banc de parité a échoué (${preuve.bilan?.echecs ?? '?'} échecs).`;
  if (preuve.empreinte !== empreintePaquet(dossier))
    return 'le paquet a changé depuis le banc de parité : relancer node bin/parite-grolot.mjs.';
  return null;
}
