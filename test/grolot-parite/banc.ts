// Fixtures du banc : une app de bureau par worker, une pièce neuve par scénario, fermée après confirmation
// d'enregistrement.
import { test as base, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { deposerPiece, fichierEnregistre } from './lib/api';
import { AppBureau, Editeur } from './lib/app';
import { env } from './lib/env';
import { fabriquerClasseur, lireClasseur, type Classeur, type FeuilleSource } from './lib/xlsx';

type Ouverte = { editeur: Editeur; key: string; titre: string };

export type Banc = {
  /** Dépose un classeur neuf dans l'étude de test et l'ouvre dans le tableur. */
  ouvrir: (titre: string, source: FeuilleSource[] | Uint8Array) => Promise<Editeur>;
  /** Fichier enregistré par Grolot pour la pièce ouverte, après la confirmation d'enregistrement. */
  relire: (editeur: Editeur, depuis: number) => Promise<Classeur>;
  etude: string;
};

export const test = base.extend<{ banc: Banc }, { bureau: AppBureau }>({
  bureau: [
    // oxlint-disable-next-line no-empty-pattern -- Playwright exige la déstructuration des fixtures.
    async ({}, utiliser) => {
      const bureau = await AppBureau.lancer();
      await utiliser(bureau);
      await bureau.fermer();
    },
    { scope: 'worker', timeout: 180_000 },
  ],
  banc: async ({ bureau }, utiliser, info) => {
    const { etude } = JSON.parse(readFileSync(join(env.travail(), 'etat.json'), 'utf8')) as { etude: string };
    const ouvertes: Ouverte[] = [];
    const banc: Banc = {
      etude,
      ouvrir: async (titre, source) => {
        const nom = `${titre} ${info.workerIndex}-${Date.now().toString(36)}`;
        const octets = source instanceof Uint8Array ? source : fabriquerClasseur(source);
        const piece = await deposerPiece(etude, `${nom}.xlsx`, octets);
        const editeur = await bureau.ouvrirPiece(etude, piece.key, nom);
        ouvertes.push({ editeur, key: piece.key, titre: nom });
        return editeur;
      },
      relire: async (editeur, depuis) => {
        await editeur.attendreEnregistrement(depuis);
        const ouverte = ouvertes.find((o) => o.editeur === editeur);
        if (!ouverte) throw new Error('Pièce inconnue du banc.');
        const octets = await fichierEnregistre(etude, ouverte.key);
        // Le fichier enregistré accompagne le résultat du scénario, pour examiner un écart.
        await info.attach('enregistre.xlsx', {
          body: Buffer.from(octets),
          contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        return lireClasseur(octets);
      },
    };
    await utiliser(banc);
    // Jamais de fermeture avant la confirmation d'enregistrement : rien ne reste en route.
    await bureau.quitter(etude);
  },
});

/**
 * Écart connu avec Excel et Google Sheets, listé dans docs/grolot/parite-tableur.md : le scénario décrit le
 * comportement attendu et doit échouer. S'il passe, Playwright le signale et la ligne du référentiel est à revoir.
 */
export function ecart(id: string, priorite: 'P1' | 'P2' | 'P3', constat: string): void {
  test.info().annotations.push({ type: 'écart', description: `${id} (${priorite}) ${constat}` });
  test.fail();
}

/** Espaces insécables et fines du format français ramenés à l'espace simple, pour comparer un affichage. */
export const texte = (v: string) => v.replace(/[\u00a0\u202f]/g, ' ');

/** Numéro de série Excel d'une date (jours depuis le 30/12/1899). */
export const serie = (annee: number, mois: number, jour: number) =>
  (Date.UTC(annee, mois - 1, jour) - Date.UTC(1899, 11, 30)) / 86_400_000;

export { expect };
