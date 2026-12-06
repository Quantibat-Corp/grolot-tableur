// Aller-retour xlsx (docs/grolot/parite-tableur.md, famille ART) : un fichier ouvert, modifié sur une cellule,
// enregistré par Grolot, puis relu. Tout ce qui n'a pas été touché doit revenir à l'identique : cellules,
// formules, formats, largeurs, hauteurs, fusions, volets, masquage, filtre, noms des feuilles.
//
// Les fichiers de référence produits par Excel et Google Sheets vivent dans test/grolot-parite/references/,
// décrits par references.json ; tant qu'il n'y en a pas, leurs scénarios sont sautés avec « référence manquante ».
import { existsSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { expect, serie, test } from './banc';
import { lireClasseur, type Classeur, type FeuilleSource } from './lib/xlsx';

const REFERENCES = join(dirname(fileURLToPath(import.meta.url)), 'references');

type Reference = {
  fichier: string;
  /** Application qui a produit le fichier, vérifiée dans docProps/app.xml (absent d'un export Google Sheets). */
  application: 'Microsoft Excel' | 'Google Sheets';
  /** Cellule libre de la feuille active à l'ouverture, modifiée au clavier pendant le scénario. */
  cellule: string;
};

/**
 * Formule comparée sans les espaces hors chaînes : l'éditeur réécrit « TEXT(C2, B2) » en « TEXT(C2,B2) » dans
 * certaines formules partagées, sans changer le calcul (écart ART-04 du référentiel).
 */
const formuleNormale = (f: string | null | undefined): string | null =>
  f == null ? null : f.split(/("(?:[^"]|"")*")/).map((m, i) => (i % 2 ? m : m.replace(/\s+/g, ''))).join('');

/** Différences entre deux classeurs, hors cellules modifiées par le scénario. */
export function differences(avant: Classeur, apres: Classeur, modifiees: Set<string>): string[] {
  const ecarts: string[] = [];
  const noms = (c: Classeur) => c.feuilles.map((f) => f.nom);
  if (JSON.stringify(noms(avant)) !== JSON.stringify(noms(apres))) ecarts.push(`feuilles : ${noms(avant)} → ${noms(apres)}`);
  for (const fa of avant.feuilles) {
    const fb = apres.feuilles.find((f) => f.nom === fa.nom);
    if (!fb) continue;
    const refs = new Set([...fa.cellules.keys(), ...fb.cellules.keys()]);
    for (const ref of refs) {
      if (modifiees.has(`${fa.nom}!${ref}`)) continue;
      const a = fa.cellules.get(ref);
      const b = fb.cellules.get(ref);
      const va = a?.valeur ?? null;
      const vb = b?.valeur ?? null;
      const egal = typeof va === 'number' && typeof vb === 'number' ? Math.abs(va - vb) < 1e-9 : va === vb;
      if (!egal) ecarts.push(`${fa.nom}!${ref} valeur : ${JSON.stringify(va)} → ${JSON.stringify(vb)}`);
      if (formuleNormale(a?.formule) !== formuleNormale(b?.formule)) ecarts.push(`${fa.nom}!${ref} formule : ${a?.formule} → ${b?.formule}`);
      if (va !== null && (a?.format ?? 'General') !== (b?.format ?? 'General'))
        ecarts.push(`${fa.nom}!${ref} format : ${a?.format} → ${b?.format}`);
    }
    for (const [col, info] of fa.colonnes) {
      const b = fb.colonnes.get(col);
      if (info.largeur !== null && Math.abs((b?.largeur ?? 0) - info.largeur) > 0.6)
        ecarts.push(`${fa.nom} colonne ${col} largeur : ${info.largeur} → ${b?.largeur}`);
      if (info.masquee !== (b?.masquee ?? false)) ecarts.push(`${fa.nom} colonne ${col} masquée : ${info.masquee} → ${b?.masquee}`);
    }
    for (const [ligne, info] of fa.lignes) {
      const b = fb.lignes.get(ligne);
      if (info.hauteur !== null && Math.abs((b?.hauteur ?? 15) - info.hauteur) > 0.6)
        ecarts.push(`${fa.nom} ligne ${ligne} hauteur : ${info.hauteur} → ${b?.hauteur}`);
      if (info.masquee !== (b?.masquee ?? false)) ecarts.push(`${fa.nom} ligne ${ligne} masquée : ${info.masquee} → ${b?.masquee}`);
    }
    if (JSON.stringify([...fa.fusions].sort()) !== JSON.stringify([...fb.fusions].sort()))
      ecarts.push(`${fa.nom} fusions : ${fa.fusions} → ${fb.fusions}`);
    if (JSON.stringify(fa.figees) !== JSON.stringify(fb.figees))
      ecarts.push(`${fa.nom} volets : ${JSON.stringify(fa.figees)} → ${JSON.stringify(fb.figees)}`);
    if (fa.filtre !== fb.filtre) ecarts.push(`${fa.nom} filtre : ${fa.filtre} → ${fb.filtre}`);
  }
  return ecarts;
}

/** Classeur synthétique complet : ce qu'on trouve dans un bordereau de prix, sans aucune donnée réelle. */
const complet: FeuilleSource[] = [
  {
    nom: 'Bordereau',
    lignes: [
      ['N°', 'Désignation', 'Unité', 'Quantité', 'Prix unitaire', 'Total', 'Date'],
      ['1.1', 'Enduit de rebouchage', 'm²', { v: 12.5, fmt: '0.00' }, { v: 1234.5, fmt: '#,##0.00 [$€-40C]' }, { f: 'D2*E2', fmt: '#,##0.00' }, { v: serie(2026, 3, 1), fmt: 'dd/mm/yyyy' }],
      ['1.2', 'Peinture acrylique deux couches', 'm²', { v: 40, fmt: '0.00' }, { v: 8.75, fmt: '#,##0.00 [$€-40C]' }, { f: 'D3*E3', fmt: '#,##0.00' }, null],
      ['1.3', 'Toile de verre', 'm²', { v: 0.5, fmt: '0%' }, 3, { f: 'IF(D4>0,D4*E4,0)', fmt: '#,##0.00' }, null],
      [null, 'Total HT', null, null, null, { f: 'SUM(F2:F4)', fmt: '#,##0.00' }, null],
      [null, 'TVA', null, null, { v: 0.2, fmt: '0.0%' }, { f: 'ROUND(F5*E6,2)', fmt: '#,##0.00' }, null],
    ],
    largeurs: { A: 6, B: 38, C: 8, D: 11, E: 14, F: 14, G: 12 },
    hauteurs: { 1: 28 },
    fusions: ['B5:E5'],
    figer: { lignes: 1, colonnes: 0 },
    masquees: { colonnes: ['G'] },
  },
  { nom: 'Notes', lignes: [['Libre'], ["Texte avec apostrophe d'usage"], ['=pas une formule']] },
];

test.describe('Aller-retour xlsx', () => {
  test('ART-01 Un classeur complet revient identique après une modification', async ({ banc }) => {
    const { fabriquerClasseur } = await import('./lib/xlsx');
    const octets = fabriquerClasseur(complet);
    const avant = await lireClasseur(octets);
    const e = await banc.ouvrir('AllerRetour', octets);
    const t0 = Date.now();
    await e.cliquer('C3');
    await e.taper('ens');
    await e.touche('Enter');
    const apres = await banc.relire(e, t0);
    expect(apres.feuille('Bordereau').cellules.get('C3')?.valeur).toBe('ens');
    expect(apres.feuille('Bordereau').cellules.get('F5')?.valeur).toBeCloseTo(15431.25 + 350 + 1.5, 6);
    expect(differences(avant, apres, new Set(['Bordereau!C3', 'Bordereau!F2', 'Bordereau!F3', 'Bordereau!F4', 'Bordereau!F5', 'Bordereau!F6']))).toEqual([]);
  });

  const manifeste = join(REFERENCES, 'references.json');
  const references: Reference[] = existsSync(manifeste) ? JSON.parse(readFileSync(manifeste, 'utf8')) : [];
  for (const application of ['Microsoft Excel', 'Google Sheets'] as const) {
    const fichiers = references.filter((r) => r.application === application);
    if (!fichiers.length) {
      test(`ART-${application === 'Microsoft Excel' ? '02' : '03'} Fichier produit par ${application}`, () => {
        test.info().annotations.push({ type: 'référence manquante', description: `aucun fichier ${application} dans test/grolot-parite/references` });
        test.skip(true, `référence manquante : aucun fichier ${application}`);
      });
      continue;
    }
    for (const reference of fichiers) {
      test(`ART-${application === 'Microsoft Excel' ? '02' : '03'} ${reference.fichier} (${application}) revient identique`, async ({ banc }) => {
        const octets = new Uint8Array(readFileSync(join(REFERENCES, reference.fichier)));
        const avant = await lireClasseur(octets);
        // Excel écrit son nom dans docProps/app.xml (Excel, Excel pour Mac, Excel Online) ; l'export de Google
        // Sheets n'a pas de docProps/app.xml.
        if (application === 'Microsoft Excel') expect(avant.application).toMatch(/Excel/);
        else expect(avant.application ?? null).toBeNull();
        const e = await banc.ouvrir(reference.fichier.replace(/\.xlsx$/, ''), octets);
        // La saisie va dans la feuille que le fichier ouvre (onglet actif), pas forcément la première.
        const feuille: string = await e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName());
        const t0 = Date.now();
        await e.cliquer(reference.cellule);
        await e.taper('Grolot');
        await e.touche('Enter');
        const apres = await banc.relire(e, t0);
        expect(apres.feuille(feuille).cellules.get(reference.cellule)?.valeur).toBe('Grolot');
        expect(differences(avant, apres, new Set([`${feuille}!${reference.cellule}`]))).toEqual([]);
      });
    }
  }
});
