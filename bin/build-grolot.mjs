#!/usr/bin/env node
/**
 * Paquet des éditeurs embarqués dans l'app de bureau Grolot, tiré de `dist/` (lancer `pnpm run build` avant).
 *
 * Grolot ouvre des classeurs (Métré, Chiffrage, pièces), des documents Word et des PDF (pièces du Dépôt) :
 * les éditeurs de présentation et de Visio sont retirés, ainsi que les polices des écritures non latines dont
 * aucun nom n'est appelé en dur par le moteur (SimSun et Microsoft YaHei restent : `sdk-all.js` les nomme comme
 * polices par défaut ; NanumGothic reste pour le coréen). Le catalogue des polices est réécrit en conséquence : le
 * moteur ne choisit plus de lui-même une famille retirée, et un document qui en nomme une s'affiche dans la police
 * gardée de son écriture (NanumGothic pour le coréen, SimSun sinon) au lieu d'échouer sur un fichier absent. Les
 * lignes du catalogue restent en place, la vignette de chaque police étant tirée de sa position. Le logo et les
 * mentions d'ONLYOFFICE ne sont pas touchés (AGPL, section 7(b)). La mesure d'audience Google du site d'origine est
 * retirée des pages : l'app de bureau n'envoie rien à Google. Le répertoire produit est archivé tel quel.
 *
 * Le paquet produit n'a pas de preuve de parité (le répertoire cible est recréé) : il ne se publie que par
 * bin/publier-grolot.mjs, qui lance le banc de parité dans l'app de bureau et refuse l'archive s'il échoue.
 *
 * Usage : node bin/build-grolot.mjs [dist] [dist-grolot]
 */
import { cpSync, existsSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { join, relative, sep } from 'node:path';
import { decode, encode } from './lib/selection-bin.mjs';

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
  /^Nanum(?!Gothic$)/,
  /^Tibetan Machine/,
  /^Droid Sans Fallback/,
  /^Noto Sans (Cuneiform|EgyptHiero)/,
  /^Padauk/,
  /^Abyssinica/,
];

function lireCatalogue(dist) {
  const window = {};
  new Function('window', readFileSync(join(dist, 'sdkjs/common/AllFonts.js'), 'utf8'))(window);
  return window;
}

function famillesParFichier(dist) {
  const window = lireCatalogue(dist);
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
    if ([...familles].every(retiree)) {
      retirees.add(fichier);
    }
  }
  return retirees;
}

const retiree = (famille) => FAMILLES_RETIREES.some((motif) => motif.test(famille));

/** Liste de choix des polices (`g_fonts_selection_bin`) sans les familles retirées. */
function selectionSansRetirees(base64) {
  const selection = decode(base64);
  return encode({ ...selection, records: selection.records.filter((fiche) => !retiree(fiche.name)) });
}

// Police gardée qui remplace une famille retirée de la même écriture ; SimSun pour les autres.
const REPLIS = [{ motif: /^(Noto Sans KR|Nanum)/, famille: 'NanumGothic' }];
const REPLI_PAR_DEFAUT = 'SimSun';

/** Catalogue réécrit : les fichiers retirés pointent vers une police gardée, la liste de choix ignore leurs familles. */
function catalogueSansPolicesRetirees(dist, retirees) {
  const catalogue = lireCatalogue(dist);
  const fichiers = catalogue.__fonts_files;
  const familles = famillesParFichier(dist);
  const fichierDe = (famille) => {
    const ligne = catalogue.__fonts_infos.find((candidate) => candidate[0] === famille);
    return ligne && ligne[1] >= 0 && !retirees.has(fichiers[ligne[1]]) ? fichiers[ligne[1]] : null;
  };
  const parDefaut = fichierDe(REPLI_PAR_DEFAUT) ?? fichiers.find((fichier) => !retirees.has(fichier));
  const repliDe = (fichier) => {
    const noms = [...(familles.get(fichier) ?? [])];
    const repli = REPLIS.find(({ motif }) => noms.some((nom) => motif.test(nom)));
    return (repli && fichierDe(repli.famille)) ?? parDefaut;
  };
  catalogue.__fonts_files = fichiers.map((fichier) => (retirees.has(fichier) ? repliDe(fichier) : fichier));
  if (catalogue.g_fonts_selection_bin)
    catalogue.g_fonts_selection_bin = selectionSansRetirees(catalogue.g_fonts_selection_bin);
  return `\uFEFF${Object.entries(catalogue)
    .map(([cle, valeur]) => `window[${JSON.stringify(cle)}] = ${JSON.stringify(valeur)};`)
    .join('\n')}\n`;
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

writeFileSync(join(cible, 'sdkjs/common/AllFonts.js'), catalogueSansPolicesRetirees(source, polices));

// La balise Google Analytics du site d'origine, son script d'amorçage et les origines Google de la politique de
// sécurité des pages.
const MESURE_GOOGLE =
  /\s*<script async src="https:\/\/www\.googletagmanager\.com\/gtag\/js[^"]*"><\/script>\s*<script>[\s\S]*?gtag\('config',[^)]*\);?\s*<\/script>/g;
const ORIGINES_GOOGLE =
  / https:\/\/(?:www\.googletagmanager\.com|www\.google-analytics\.com|\*\.google-analytics\.com)/g;
const pagesAvecGoogle = [];
const sansGoogle = (dossier) => {
  for (const entree of readdirSync(dossier)) {
    const chemin = join(dossier, entree);
    if (statSync(chemin).isDirectory()) sansGoogle(chemin);
    if (!entree.endsWith('.html')) continue;
    const page = readFileSync(chemin, 'utf8').replace(MESURE_GOOGLE, '').replace(ORIGINES_GOOGLE, '');
    writeFileSync(chemin, page);
    if (/googletagmanager|google-analytics|gtag\(/.test(page)) pagesAvecGoogle.push(relative(cible, chemin));
  }
};
sansGoogle(cible);
if (pagesAvecGoogle.length) {
  console.error(`Mesure d'audience Google encore présente : ${pagesAvecGoogle.join(', ')}.`);
  process.exit(1);
}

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
console.log(`Publication : node bin/publier-grolot.mjs <version> --sans-build (banc de parité obligatoire).`);
