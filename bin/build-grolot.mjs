#!/usr/bin/env node
/**
 * Paquet des éditeurs embarqués dans l'app de bureau Grolot, tiré de `dist/` (lancer `pnpm run build` avant).
 *
 * Grolot ouvre des classeurs (Métré, Chiffrage, pièces), des documents Word et des PDF (pièces du Dépôt) :
 * les éditeurs de présentation et de Visio sont retirés, ainsi que les polices des écritures non latines dont
 * aucun nom n'est appelé en dur par le moteur (SimSun et Microsoft YaHei restent : `sdk-all.js` les nomme comme
 * polices par défaut). Le logo et les mentions d'ONLYOFFICE ne sont pas touchés (AGPL, section 7(b)). Le
 * répertoire produit est archivé tel quel.
 *
 * Usage : node bin/build-grolot.mjs [dist] [dist-grolot]
 */
import { cpSync, existsSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { join, relative, sep } from 'node:path';

const source = process.argv[2] || 'dist';
const cible = process.argv[3] || 'dist-grolot';

const EDITEURS_GARDES = [
  'sdkjs/cell',
  'sdkjs/word',
  'sdkjs/pdf',
  'web-apps/apps/spreadsheeteditor',
  'web-apps/apps/documenteditor',
  'web-apps/apps/pdfeditor',
];

const EDITEURS_RETIRES = [
  'sdkjs/slide',
  'sdkjs/visio',
  'web-apps/apps/presentationeditor',
  'web-apps/apps/visioeditor',
  '_corpus',
];

// Familles des écritures CJK, coréenne, tibétaine, birmane, éthiopienne et historiques.
const FAMILLES_RETIREES = [
  /^AR PL /,
  /^WenQuanYi/,
  /^Takao/,
  /^Noto Sans KR/,
  /^Nanum/,
  /^Tibetan Machine/,
  /^Droid Sans Fallback/,
  /^Noto Sans (Cuneiform|EgyptHiero)/,
  /^Padauk/,
  /^Abyssinica/,
];

function famillesParFichier(dist) {
  const window = {};
  new Function('window', readFileSync(join(dist, 'sdkjs/common/AllFonts.js'), 'utf8'))(window);
  const fichiers = window.__fonts_files;
  const resultat = new Map();
  for (const ligne of window.__fonts_infos) {
    for (let k = 1; k < ligne.length; k += 2) {
      if (ligne[k] < 0) continue;
      const fichier = fichiers[ligne[k]];
      if (!resultat.has(fichier)) resultat.set(fichier, new Set());
      resultat.get(fichier).add(ligne[0]);
    }
  }
  return resultat;
}

function policesRetirees(dist) {
  const retirees = new Set();
  for (const [fichier, familles] of famillesParFichier(dist)) {
    if ([...familles].every((famille) => FAMILLES_RETIREES.some((motif) => motif.test(famille)))) {
      retirees.add(fichier);
    }
  }
  return retirees;
}

if (!existsSync(join(source, 'editor.html'))) {
  console.error(`${source}/editor.html introuvable : lancer pnpm run build d'abord.`);
  process.exit(1);
}
const absents = EDITEURS_GARDES.filter((editeur) => !existsSync(join(source, editeur)));
if (absents.length) {
  console.error(`${source} incomplet : ${absents.join(', ')} introuvable.`);
  process.exit(1);
}
const polices = policesRetirees(source);
const exclus = new Set([...EDITEURS_RETIRES, ...[...polices].map((fichier) => `fonts/${fichier}`)]);

rmSync(cible, { recursive: true, force: true });
cpSync(source, cible, {
  recursive: true,
  filter: (chemin) => !exclus.has(relative(source, chemin).split(sep).join('/')),
});

let taille = 0;
const parcourir = (dossier) => {
  for (const entree of readdirSync(dossier)) {
    const chemin = join(dossier, entree);
    const info = statSync(chemin);
    if (info.isDirectory()) parcourir(chemin);
    else taille += info.size;
  }
};
parcourir(cible);
writeFileSync(
  join(cible, 'grolot-build.json'),
  `${JSON.stringify(
    { policesRetirees: [...polices].sort(), editeursGardes: EDITEURS_GARDES, editeursRetires: EDITEURS_RETIRES },
    null,
    2,
  )}\n`,
);
console.log(`${cible} : ${(taille / 1e6).toFixed(0)} Mo, ${polices.size} polices retirées.`);
