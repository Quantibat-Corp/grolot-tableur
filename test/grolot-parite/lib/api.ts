// Appels à l'API locale : AO de test, étude dédiée recréée à chaque run, pièces déposées pour un scénario.
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { env, identifiants, verifierLocal } from './env';

let jeton: string | null = null;
let rafraichissement: string | null = null;

/**
 * Jeton d'accès du banc. Il expire vite (15 min) : on le rafraîchit dans la même session. Se reconnecter ouvrirait
 * une session de plus, et le compte e2e en a un nombre borné : au-delà, la plus ancienne, celle de l'app, est fermée.
 */
async function connexion(): Promise<string> {
  if (jeton) return jeton;
  verifierLocal();
  if (rafraichissement) {
    const reponse = await fetch(`${env.apiUrl()}/jwt/refresh/`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ refresh: rafraichissement }),
    });
    if (reponse.ok) {
      jeton = ((await reponse.json()) as { access: string }).access;
      return jeton;
    }
    rafraichissement = null;
  }
  const reponse = await fetch(`${env.apiUrl()}/jwt/create/`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(identifiants()),
  });
  if (!reponse.ok) throw new Error(`Connexion à l'API locale refusée (${reponse.status}).`);
  const jetons = (await reponse.json()) as { access: string; refresh?: string };
  jeton = jetons.access;
  rafraichissement = jetons.refresh ?? null;
  return jeton;
}

/** API locale redémarrée pendant un run : on attend son retour plutôt que d'échouer le scénario. */
const ATTENTE_API = 90_000;

async function appel(methode: string, chemin: string, corps?: unknown): Promise<Response> {
  const limite = Date.now() + ATTENTE_API;
  for (let essai = 0; ; essai++) {
    const entetes: Record<string, string> = { Authorization: `JWT ${await connexion()}` };
    let body: BodyInit | undefined;
    if (corps instanceof FormData) body = corps;
    else if (corps !== undefined) {
      entetes['Content-Type'] = 'application/json';
      body = JSON.stringify(corps);
    }
    let reponse: Response;
    try {
      reponse = await fetch(`${env.apiUrl()}${chemin}`, { method: methode, headers: entetes, body });
    } catch (erreur) {
      if (Date.now() > limite) throw erreur;
      await new Promise((fin) => setTimeout(fin, 2_000));
      continue;
    }
    // Jeton expiré : rafraîchi une fois dans la même session (ou session rouverte si elle a été fermée ailleurs).
    if (reponse.status === 401 && essai === 0) {
      jeton = null;
      continue;
    }
    return reponse;
  }
}

async function json<T>(methode: string, chemin: string, corps?: unknown): Promise<T> {
  const reponse = await appel(methode, chemin, corps);
  if (!reponse.ok) throw new Error(`${methode} ${chemin} : ${reponse.status} ${(await reponse.text()).slice(0, 300)}`);
  const texte = await reponse.text();
  return (texte ? JSON.parse(texte) : null) as T;
}

/** Lot de l'AO privé de test, créé au besoin dans la base locale (test/grolot-parite/outils/ao-de-test.py). */
export function lotDeTest(): string {
  verifierLocal();
  // Poste sans l'API à côté (une machine Windows qui joint l'API d'un autre poste) : le lot créé là-bas est donné.
  const donne = process.env.GROLOT_PARITE_LOT_ID;
  if (donne) return donne;
  const python = process.platform === 'win32' ? 'venv/Scripts/python.exe' : 'venv/bin/python';
  const sortie = execFileSync(join(env.apiDir(), python), ['manage.py', 'shell'], {
    cwd: env.apiDir(),
    input: readFileSync(join(dirname(fileURLToPath(import.meta.url)), '../outils/ao-de-test.py')),
    env: {
      ...process.env,
      DJANGO_ENV: 'local',
      DATABASE_NAME: env.apiBase(),
      GROLOT_E2E_EMAIL: identifiants().email,
      GROLOT_PARITE_LOT: env.lot(),
    },
    stdio: ['pipe', 'pipe', 'pipe'],
  }).toString();
  const lot = /LOT=([0-9a-f-]{36})/.exec(sortie)?.[1];
  if (!lot) throw new Error(`AO de test non créé : ${sortie.slice(-300)}`);
  return lot;
}

/** Étude du banc, supprimée puis recréée : aucune pièce d'un run précédent ne survit. */
export async function etudeNeuve(lot: string): Promise<string> {
  const ancienne = await json<{ id: string }>('POST', '/etudes/', { tender_lot: lot });
  const suppression = await appel('DELETE', `/etudes/${ancienne.id}/delete-complete/`);
  if (!suppression.ok && suppression.status !== 404)
    throw new Error(`Suppression de l'étude de test : ${suppression.status}`);
  const neuve = await json<{ id: string }>('POST', '/etudes/', { tender_lot: lot });
  return neuve.id;
}

/**
 * Ligne de métré synthétique ajoutée à la main : le Métré montre le classeur dès qu'une ligne existe (sans ligne,
 * la page propose « Générer le métré »).
 */
export async function ligneDeMetre(etude: string): Promise<void> {
  await json('POST', `/metre/etudes/${etude}/article-lines/`, { title: 'Ligne du banc de parité', unit: 'm2' });
}

export type Piece = { key: string; editor: string };

/** Dépose un fichier comme document de l'étude ; il s'ouvre dans l'éditeur de son format. */
export async function deposerPiece(etude: string, nom: string, octets: Uint8Array): Promise<Piece> {
  const corps = new FormData();
  corps.set('title', nom.replace(/\.[^.]+$/, ''));
  corps.set('envelope', 'offer');
  corps.set('file', new Blob([octets as Uint8Array<ArrayBuffer>]), nom);
  return json<Piece>('POST', `/etudes/${etude}/pieces/uploads/`, corps);
}

/** Fichier enregistré de la pièce, tel que Grolot le sert. */
export async function fichierEnregistre(etude: string, key: string): Promise<Uint8Array> {
  const reponse = await appel('GET', `/etudes/${etude}/pieces/${key}/document/office/`);
  if (!reponse.ok) throw new Error(`Lecture du fichier ${key} : ${reponse.status}`);
  return new Uint8Array(await reponse.arrayBuffer());
}

export async function retirerPiece(etude: string, key: string): Promise<void> {
  await appel('DELETE', `/etudes/${etude}/pieces/${key}/document/`);
}

/** Classeur Métré et Chiffrage de l'étude, tel que l'API l'a enregistré (feuilles, lignes, colonnes, cellules). */
export async function classeurEnregistre(etude: string): Promise<any | null> {
  const liste = await json<{ id: string }[]>('GET', `/metre/etudes/${etude}/classeurs/`);
  if (!liste.length) return null;
  return json('GET', `/metre/etudes/${etude}/classeurs/${liste[0].id}/`);
}

/**
 * Écrit une cellule du classeur par l'API, comme un agent (origine « agent ») : le poste la reçoit à l'ouverture.
 * ``ligne`` et ``colonne`` sont des positions (0 = première) dans la feuille enregistrée.
 */
export async function ecrireParGrolot(
  etude: string,
  feuille: string,
  ligne: number,
  colonne: number,
  cellule: { t: 'n' | 's'; v: string; f?: string },
): Promise<void> {
  const classeur = await classeurEnregistre(etude);
  const cible = (classeur?.feuilles ?? []).find((f: any) => f.nom === feuille);
  if (!cible) throw new Error(`Feuille ${feuille} absente du classeur enregistré.`);
  // Une feuille vide n'a ni ligne ni colonne enregistrée : elles sont insérées comme le poste le ferait.
  const operations: unknown[] = [];
  const ids = (cle: 'lignes' | 'colonnes', jusqua: number): string[] => {
    const existants = cible[cle].map((item: any) => item.id);
    const neufs = Array.from({ length: Math.max(0, jusqua + 1 - existants.length) }, () => crypto.randomUUID());
    if (neufs.length)
      operations.push({ op: `${cle}.inserer`, feuille: cible.id, ids: neufs, position: existants.length });
    return [...existants, ...neufs];
  };
  const l = ids('lignes', ligne)[ligne];
  const c = ids('colonnes', colonne)[colonne];
  operations.push({ op: 'cellules.ecrire', feuille: cible.id, cellules: [{ l, c, ...cellule }] });
  await json('POST', `/metre/etudes/${etude}/classeurs/${classeur.id}/operations/`, {
    base_version: classeur.version,
    origine: 'agent',
    operations,
  });
}

/** Ajoute au classeur une feuille vide, si elle n'y est pas déjà : celle où le banc fait ses saisies libres. */
export async function assurerFeuilleLibre(etude: string, nom: string): Promise<void> {
  const classeur = await classeurEnregistre(etude);
  if (!classeur || classeur.feuilles.some((f: any) => f.nom === nom)) return;
  await json('POST', `/metre/etudes/${etude}/classeurs/${classeur.id}/operations/`, {
    base_version: classeur.version,
    origine: 'agent',
    operations: [{ op: 'feuille.creer', id: crypto.randomUUID(), nom, position: classeur.feuilles.length }],
  });
}
