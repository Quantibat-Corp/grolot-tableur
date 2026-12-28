# Référentiel de parité du tableur Grolot

Ce que les utilisateurs font dans les pièces, le Métré et le Chiffrage doit marcher comme dans Excel et Google
Sheets. Chaque ligne décrit un comportement, sa référence, son état dans le tableur Grolot et le scénario qui le
prouve dans `test/grolot-parite/`.

## Lire le référentiel

- **Référence** : `Excel` (Excel pour Mac, version française), `Sheets` (Google Sheets, langue française) ou les
  deux. Les raccourcis sont ceux du Mac ; Cmd correspond à Ctrl sous Windows.
- **État** :
  - `natif` : OnlyOffice le fait déjà comme la référence ;
  - `Grolot` : modifié ou ajouté par `lib/grolot/` (grille bornée, insertion, synchronisation du classeur,
    raccourcis de `commandes.ts`, poignée de `poignee.ts`, formules partagées de `formules-partagees.ts`) ou par l'app de bureau (menu Édition, `electron/menu-edition.ts`
    de la webapp) ;
  - `manquant` : écart avec la référence, avec sa priorité. Le scénario décrit le comportement attendu et il est
    marqué `ecart(...)` : il doit échouer. S'il se met à passer, Playwright le signale et le run échoue : la ligne
    passe alors en `natif` ou `Grolot`.
- **Priorité d'un écart** : `P1` gêne un geste courant de métré ou de chiffrage, ou peut fausser un montant ;
  `P2` geste fréquent avec un contournement simple ; `P3` confort ou usage rare.
- **Test** : identifiant du scénario, qui commence son titre ; `non couvert` quand le comportement n'est pas encore couvert.

Les écarts ne se corrigent pas dans ce référentiel : chacun devient un ticket du tableur.

## Méthode

La suite pilote l'app de bureau réelle avec Playwright Electron : vrais clics de souris aux coordonnées des
cellules (calculées par l'éditeur, volets figés et défilement compris), vraies touches, glisser de la poignée et des bordures, menus contextuels. Chaque scénario :

1. dépose un classeur neuf (données synthétiques, jamais tirées d'un DCE) dans une étude de test locale,
   recréée avant chaque run sur un AO privé `TEST-PARITE-TABLEUR` ;
2. l'ouvre dans le tableur comme une pièce ;
3. agit comme un utilisateur ;
4. vérifie le modèle de la feuille (valeur affichée, formule, sélection, dimensions) ;
5. attend la confirmation d'enregistrement (envoi réussi, état « Enregistré » dans la barre, plus aucun envoi
   pendant le délai d'export), relit le fichier que Grolot sert et compare cellules, formules, formats et
   dimensions ;
6. joint au résultat le fichier enregistré (`enregistre.xlsx` dans `.artifacts/grolot-parite/rapport.json`),
   pour examiner un écart ;
7. ne quitte l'éditeur qu'après cette confirmation, même en cas d'échec.

Le classeur Métré et Chiffrage (famille CLA) s'ouvre comme pour l'utilisateur : étude avec une ligne de métré
ajoutée à la main (sans ligne, la page propose « Générer le métré »), bouton « Commencer », puis le classeur affiché (l'éditeur chargé d'avance, caché, n'est jamais visé).

Limites connues du banc :

- Les touches de Playwright arrivent à la page sans passer par le menu de l'app. Sur macOS, Cmd+Z, Cmd+Maj+Z,
  Cmd+X, Cmd+C, Cmd+V et Cmd+A sont des raccourcis du menu Édition : la famille APP les déclenche par ce menu.
  Le banc active l'app avant chaque clic de menu, comme l'utilisateur. La famille suppose une app de bureau qui
  contient `electron/menu-edition.ts` : avec une webapp plus ancienne, APP-01, APP-02, APP-05 et APP-06 échouent.
  CC-09 suppose aussi la lecture du presse-papiers accordée au tableur (`electron/permissions-tableur.ts`).
- Le collage « depuis Excel » et « depuis Sheets » remplit le presse-papiers du système avec les formats que ces
  applications y déposent (HTML Office ou `google-sheets-html-origin`, et texte tabulé), sans lancer Excel ni Sheets.
- Les fichiers Excel et Google Sheets de l'aller-retour sont des fichiers publics d'Apache POI (voir plus bas),
  pas des bordereaux métier : ils couvrent formats, formules partagées, volets, dimensions, validations, mais
  pas un DPGF complet.

## Lancer le banc

Prérequis, tous locaux : l'API sur `127.0.0.1:8000` avec sa base de développement, l'app de bureau construite en
local dans une webapp (`npx vite build --config vite.desktop.config.ts && node scripts/build-desktop.mjs local`,
précédé de `pnpm cartography:prepare:worker`), un compte e2e local dont l'adresse et le mot de passe sont dans deux
fichiers `email` et `password` d'un dossier hors dépôt.

```bash
export GROLOT_WEBAPP_DIR=<webapp avec dist/electron et dist/desktop>
export GROLOT_API_DIR=<worktree de l'API locale>
export GROLOT_E2E_IDENTIFIANTS=<dossier des fichiers email et password>
node bin/parite-grolot.mjs                 # suite complète sur dist-grolot, preuve écrite si tout passe
test/grolot-parite/lancer.sh insertion     # une famille, sans preuve
```

Le banc lance l'app depuis son propre dossier (`.artifacts/grolot-parite/app`) avec son propre profil : une app
Grolot déjà ouverte sur le poste n'est ni fermée ni touchée. Avant chaque lancement, il ferme seulement une app
du banc restée ouverte par un run interrompu. Il refuse une API qui n'est pas locale, et l'AO de
test n'est créé que dans une base `DJANGO_ENV=local`. Variables facultatives : `GROLOT_TABLEUR_DIR` (paquet
essayé, `dist-grolot` par défaut), `GROLOT_API_URL`, `GROLOT_API_DATABASE`, `GROLOT_PARITE_DIR`.

Les parties tirées au sort (PAR-01, PAR-02) jouent les graines 1 à 12 ; `GROLOT_PARTIES=100-400 npx playwright test
test/e2e/grolot-deux-postes.spec.ts -g PAR` en joue d'autres, et le titre de l'essai donne la graine à rejouer.

Le banc garde une seule session du compte e2e pour ses appels à l'API et rafraîchit son jeton : le compte a un
nombre de sessions borné, et une session de plus fermerait celle de l'app au bout d'un run long.

### Sous Windows

Le banc tourne aussi dans l'app de bureau Windows. Les touches passent par Ctrl au lieu de Cmd (`ControlOrMeta`),
la famille APP est ignorée (l'app Windows n'a pas de menu Édition : ses raccourcis vont directement au tableur) et
le run compte 117 scénarios. Le poste Windows n'a pas besoin de l'API à côté de lui :

- l'API d'un autre poste est joignable sur `127.0.0.1:8000` (redirection de port), le banc refusant toute autre
  adresse ;
- l'AO de test est créé sur le poste de l'API avec `test/grolot-parite/outils/ao-de-test.py` et son lot est donné
  par `GROLOT_PARITE_LOT_ID` (`GROLOT_API_DIR` n'est alors plus requis) ;
- la webapp n'a besoin que de `package.json`, `electron/`, `dist/electron`, `dist/desktop` et du paquet `electron`
  pour Windows ;
- le banc est lancé dans la session ouverte de l'utilisateur, pas en service : l'app a besoin d'un bureau.

Les touches de Playwright arrivent à Chromium sans passer par le clavier du système : un poste Windows virtualisé
sur Mac donne le même résultat qu'un PC, ce qui n'est pas vrai d'un essai manuel dans la machine virtuelle.

## Verrou de publication

`node bin/publier-grolot.mjs <version>` construit le paquet, lance la suite complète, et ne produit l'archive
`grolot-tableur-<version>.tar.gz` que si `dist-grolot/grolot-parite.json` existe, porte le statut `reussi` et
l'empreinte du contenu exact du paquet. Un échec, un écart connu qui se met à passer, un run filtré ou un paquet
modifié après le banc arrêtent la publication. `--publier` crée ensuite la release GitHub.

## Fichiers de référence Excel et Google Sheets

Les fichiers de `test/grolot-parite/references/` sont décrits par `references.json` (fichier, application,
cellule vide de la feuille active à l’ouverture, que le scénario remplit au clavier). Ils viennent tous du dossier
`test-data/spreadsheet` d'Apache POI, au commit
[`dfa08541f18c3d11c0202d6f5887060329b55330`](https://github.com/apache/poi/tree/dfa08541f18c3d11c0202d6f5887060329b55330/test-data/spreadsheet),
sous licence Apache 2.0 ; ils sont repris sans modification, seul le nom change. L'attribution exigée est
dans `test/grolot-parite/references/NOTICE`. Aucun ne contient de donnée réelle.

| Fichier du banc                    | Fichier source               | Application (docProps/app.xml)                                                           | Contenu                                                                    |
| ---------------------------------- | ---------------------------- | ---------------------------------------------------------------------------------------- | -------------------------------------------------------------------------- |
| `excel-Formatting.xlsx`            | `Formatting.xlsx`            | Microsoft Excel 12                                                                       | formats de nombres et de dates, largeurs, trois feuilles                   |
| `excel-WidthsAndHeights.xlsx`      | `WidthsAndHeights.xlsx`      | Microsoft Excel Online 16                                                                | largeurs, hauteurs, ligne et colonne masquées                              |
| `excel-DateFormatTests.xlsx`       | `DateFormatTests.xlsx`       | Microsoft Macintosh Excel 16                                                             | formats de date, volets figés, deux feuilles                               |
| `excel-NumberFormatTests.xlsx`     | `NumberFormatTests.xlsx`     | Microsoft Macintosh Excel 16                                                             | formats de nombre, volets figés, deux feuilles                             |
| `excel-shared_formulas.xlsx`       | `shared_formulas.xlsx`       | Microsoft Excel 12                                                                       | formules partagées                                                         |
| `excel-simple-monthly-budget.xlsx` | `simple-monthly-budget.xlsx` | Microsoft Excel 16                                                                       | budget : fusions, formules, mise en forme conditionnelle, graphique, image |
| `sheets-64750.xlsx`                | `64750.xlsx`                 | Google Sheets (pas de docProps/app.xml, espaces de noms `mx` et `mv` de l'export Sheets) | validations de données, deux feuilles                                      |
| `sheets-66365.xlsx`                | `66365.xlsx`                 | Google Sheets (même signature)                                                           | formule matricielle et textes                                              |

Pour ajouter un fichier : le télécharger depuis un dépôt officiel dans un dossier neuf, sans l'exécuter,
vérifier `docProps/app.xml` et le contenu, puis l'ajouter au tableau ci-dessus, à `references.json` et,
si sa licence l'exige, au `NOTICE`.

## Saisie et clavier (SAI)

| ID     | Comportement attendu                                                                                      | Référence                   | État  | Test   |
| ------ | --------------------------------------------------------------------------------------------------------- | --------------------------- | ----- | ------ |
| SAI-01 | Entrée valide et descend, Tab valide et va à droite ; Entrée après des Tab revient à la colonne de départ | Excel, Sheets               | natif | SAI-01 |
| SAI-02 | Les flèches déplacent la cellule active, Maj+flèche étend la sélection                                    | Excel, Sheets               | natif | SAI-02 |
| SAI-03 | Échap abandonne la saisie et garde l'ancienne valeur                                                      | Excel, Sheets               | natif | SAI-03 |
| SAI-04 | Taper sur une cellule remplie remplace son contenu                                                        | Excel, Sheets               | natif | SAI-04 |
| SAI-05 | F2 édite la cellule, le curseur en fin de texte                                                           | Excel, Sheets               | natif | SAI-05 |
| SAI-06 | Double-clic entre en édition dans la cellule                                                              | Excel, Sheets               | natif | SAI-06 |
| SAI-07 | Suppr efface le contenu de toute la sélection                                                             | Excel, Sheets               | natif | SAI-07 |
| SAI-08 | Retour arrière vide la cellule et ouvre la saisie                                                         | Excel, Sheets               | natif | SAI-08 |
| SAI-09 | Cmd+flèche va au bout des données, Cmd+Maj+flèche sélectionne jusqu'au bout                               | Excel, Sheets               | natif | SAI-09 |
| SAI-10 | Cmd+Entrée remplit toute la sélection avec la saisie                                                      | Excel (Ctrl+Entrée), Sheets | natif | SAI-10 |
| SAI-11 | Option+Entrée insère un saut de ligne dans la cellule                                                     | Excel, Sheets               | natif | SAI-11 |
| SAI-12 | Maj+Entrée et Maj+Tab valident vers le haut et vers la gauche                                             | Excel, Sheets               | natif | SAI-12 |
| SAI-13 | Cmd+A sélectionne la plage de données autour de la cellule                                                | Excel, Sheets               | natif | SAI-13 |
| SAI-14 | La saisie semi-automatique propose une valeur de la colonne, Entrée l'accepte                             | Excel                       | natif | SAI-14 |
| SAI-15 | Une frappe qui diverge de la proposition l'emporte (« ml » sous des « m² »)                               | Excel                       | natif | SAI-15 |

## Sélection (SEL)

| ID     | Comportement attendu                                                   | Référence     | État  | Test   |
| ------ | ---------------------------------------------------------------------- | ------------- | ----- | ------ |
| SEL-01 | Un clic sur l'en-tête sélectionne la colonne entière                   | Excel, Sheets | natif | SEL-01 |
| SEL-02 | Maj+clic étend la sélection depuis la cellule active, qui reste active | Excel, Sheets | natif | SEL-02 |
| SEL-03 | Cmd+clic ajoute une seconde plage à la sélection                       | Excel, Sheets | natif | SEL-03 |
| SEL-04 | Maj+Espace sélectionne la ligne, Ctrl+Espace la colonne                | Excel, Sheets | natif | SEL-04 |
| SEL-05 | Glisser à la souris sélectionne une plage                              | Excel, Sheets | natif | SEL-05 |

## Copier-coller (CC)

| ID    | Comportement attendu                                                                                                                                                                                 | Référence                              | État   | Test                                                                                          |
| ----- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------- | ------ | --------------------------------------------------------------------------------------------- |
| CC-01 | Copier puis coller une plage reprend valeurs et formats                                                                                                                                              | Excel, Sheets                          | natif  | CC-01                                                                                         |
| CC-02 | Une formule collée ailleurs décale ses références relatives                                                                                                                                          | Excel, Sheets                          | natif  | CC-02                                                                                         |
| CC-03 | Couper puis coller déplace, les formules qui pointaient la cellule suivent                                                                                                                           | Excel, Sheets                          | natif  | CC-03                                                                                         |
| CC-04 | Une plage copiée depuis Excel se colle en cellules, nombres français (`12,5`, `1 250,75`) reconnus                                                                                                   | Excel                                  | natif  | CC-04                                                                                         |
| CC-05 | Une plage copiée depuis Google Sheets se colle en cellules                                                                                                                                           | Sheets                                 | natif  | CC-05                                                                                         |
| CC-06 | Du texte tabulé (mail, bloc-notes) se répartit en colonnes et lignes                                                                                                                                 | Excel, Sheets                          | natif  | CC-06                                                                                         |
| CC-07 | Copier depuis Grolot dépose un texte tabulé que Excel et Sheets relisent                                                                                                                             | Excel, Sheets                          | natif  | CC-07                                                                                         |
| CC-08 | Une cellule collée sur une sélection plus grande la remplit                                                                                                                                          | Excel, Sheets                          | natif  | CC-08                                                                                         |
| CC-09 | Collage des valeurs seules au clavier                                                                                                                                                                | Sheets (Cmd+Maj+V), Excel (Cmd+Ctrl+V) | Grolot | CC-09                                                                                         |
| CC-10 | Une case d'une formule étendue, coupée ou copiée sans la première, part avec sa valeur et la formule garde ses cases ; la première emmène toute l'étendue ; un vide collé dessus est repris par elle | Sheets                                 | Grolot | ETE-04 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-etendues-deplacees.test.ts` |

## Insertion et suppression (INS)

| ID     | Comportement attendu                                                                                                                                                   | Référence     | État   | Test                                                                                           |
| ------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------- | ------ | ---------------------------------------------------------------------------------------------- |
| INS-01 | Menu d'une cellule : insérer 1 ligne au-dessus, formules ajustées                                                                                                      | Excel, Sheets | Grolot | INS-01                                                                                         |
| INS-02 | Menu d'une cellule : insérer 1 ligne en dessous                                                                                                                        | Sheets        | Grolot | INS-02                                                                                         |
| INS-03 | Menu d'une cellule : insérer 1 colonne à gauche                                                                                                                        | Excel, Sheets | Grolot | INS-03                                                                                         |
| INS-04 | Menu d'une cellule : insérer 1 colonne à droite                                                                                                                        | Sheets        | Grolot | INS-04                                                                                         |
| INS-05 | En-tête de ligne : insérer 1 ligne en dessous, la ligne créée est sélectionnée                                                                                         | Sheets        | Grolot | INS-05                                                                                         |
| INS-06 | En-tête de colonne : insérer 1 colonne à droite                                                                                                                        | Sheets        | Grolot | INS-06                                                                                         |
| INS-07 | Plusieurs lignes sélectionnées : en insérer autant                                                                                                                     | Excel, Sheets | Grolot | INS-07                                                                                         |
| INS-08 | Supprimer une ligne depuis son en-tête, les sommes se resserrent                                                                                                       | Excel, Sheets | natif  | INS-08                                                                                         |
| INS-09 | Supprimer une colonne depuis son en-tête                                                                                                                               | Excel, Sheets | natif  | INS-09                                                                                         |
| INS-10 | Supprimer une ligne depuis une cellule (Supprimer > Ligne entière)                                                                                                     | Excel         | natif  | INS-10                                                                                         |
| INS-11 | Une formule qui pointe une colonne supprimée affiche `#REF!`                                                                                                           | Excel, Sheets | natif  | INS-11                                                                                         |
| INS-12 | Une ligne ou une colonne s'ajoute ou se retire au milieu d'une formule étendue, qui garde sa place et suit son résultat ; une étendue fixe (Ctrl+Maj+Entrée) la refuse | Excel         | Grolot | ETE-11 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-etendues-traversees.test.ts` |

## Poignée de recopie (REC)

| ID     | Comportement attendu                                                  | Référence              | État   | Test   |
| ------ | --------------------------------------------------------------------- | ---------------------- | ------ | ------ |
| REC-01 | Deux nombres glissés à la poignée prolongent la série                 | Excel, Sheets          | natif  | REC-01 |
| REC-02 | Une formule glissée à la poignée décale ses références                | Excel, Sheets          | natif  | REC-02 |
| REC-03 | Double-clic sur la poignée remplit jusqu'au bout des données voisines | Excel, Sheets          | natif  | REC-03 |
| REC-04 | Cmd+D recopie vers le bas                                             | Excel (Ctrl+D), Sheets | Grolot | REC-04 |
| REC-05 | Cmd+R recopie vers la droite                                          | Excel (Ctrl+R), Sheets | Grolot | REC-05 |
| REC-06 | Un texte terminé par un nombre s'incrémente (Lot 1, Lot 2)            | Excel, Sheets          | natif  | REC-06 |
| REC-07 | Un nombre seul glissé est recopié tel quel                            | Excel                  | natif  | REC-07 |
| REC-08 | La poignée lâchée au milieu d'une cellule la remplit                  | Excel, Sheets          | Grolot | REC-08 |

## Formules et recalcul (FOR)

| ID     | Comportement attendu                                                                                          | Référence           | État   | Test                                          |
| ------ | ------------------------------------------------------------------------------------------------------------- | ------------------- | ------ | --------------------------------------------- |
| FOR-01 | Une formule saisie calcule et s'enregistre                                                                    | Excel, Sheets       | natif  | FOR-01                                        |
| FOR-02 | Modifier une source recalcule les formules dépendantes, dans le fichier aussi                                 | Excel, Sheets       | natif  | FOR-02                                        |
| FOR-03 | Fonctions en français (`=SOMME`), enregistrées en anglais dans le fichier                                     | Excel FR, Sheets FR | natif  | FOR-03                                        |
| FOR-04 | Séparateur d'arguments `;`                                                                                    | Excel FR, Sheets FR | natif  | FOR-04                                        |
| FOR-05 | Virgule décimale dans une formule (`=B2*1,2`)                                                                 | Excel FR, Sheets FR | natif  | FOR-05                                        |
| FOR-06 | F4 rend une référence absolue pendant la saisie                                                               | Excel, Sheets       | natif  | FOR-06                                        |
| FOR-07 | Un clic sur une cellule pendant la saisie insère sa référence                                                 | Excel, Sheets       | natif  | FOR-07                                        |
| FOR-08 | Division par zéro : `#DIV/0!`                                                                                 | Excel, Sheets       | natif  | FOR-08                                        |
| FOR-09 | Formule vers une autre feuille (`=A2*Chiffrage!B2`)                                                           | Excel, Sheets       | natif  | FOR-09                                        |
| FOR-10 | Somme automatique : la plage au-dessus est proposée                                                           | Excel, Sheets       | natif  | FOR-10                                        |
| FOR-11 | `ARRONDI` et `MOYENNE` en français                                                                            | Excel FR, Sheets FR | natif  | FOR-11                                        |
| FOR-12 | Une formule tapée très vite est validée par Entrée : la liste des fonctions devenue sans objet ne s'ouvre pas | Excel, Sheets       | Grolot | FOR-12 (LIS-01 et LIS-02 dans l'éditeur seul) |

## Formats français (FMT)

| ID     | Comportement attendu                                                            | Référence           | État  | Test   |
| ------ | ------------------------------------------------------------------------------- | ------------------- | ----- | ------ |
| FMT-01 | `12,5` saisi est le nombre 12,5                                                 | Excel FR, Sheets FR | natif | FMT-01 |
| FMT-02 | `1 234,56` avec espace de milliers est un nombre                                | Excel FR, Sheets FR | natif | FMT-02 |
| FMT-03 | `05/12/2026` est une date jour/mois/année, au format date dans le fichier       | Excel FR, Sheets FR | natif | FMT-03 |
| FMT-04 | `5/12` est le 5 décembre de l'année en cours                                    | Excel FR, Sheets FR | natif | FMT-04 |
| FMT-05 | `12,50 €` est un montant au format euro                                         | Excel FR, Sheets FR | natif | FMT-05 |
| FMT-06 | `15%` est 0,15 au format pourcentage                                            | Excel FR, Sheets FR | natif | FMT-06 |
| FMT-07 | `-3,5` est un nombre négatif                                                    | Excel FR, Sheets FR | natif | FMT-07 |
| FMT-08 | `#,##0.00` s'affiche `1 234,50`                                                 | Excel FR, Sheets FR | natif | FMT-08 |
| FMT-09 | Une date `jj/mm/aaaa` d'un fichier s'affiche à la française et garde son format | Excel FR            | natif | FMT-09 |
| FMT-10 | Le bouton pourcentage formate la sélection                                      | Excel, Sheets       | natif | FMT-10 |
| FMT-11 | `'0123` garde son zéro comme texte                                              | Excel, Sheets       | natif | FMT-11 |

## Fusion (FUS)

| ID     | Comportement attendu                                       | Référence     | État  | Test   |
| ------ | ---------------------------------------------------------- | ------------- | ----- | ------ |
| FUS-01 | Fusionner et centrer une plage, enregistré dans le fichier | Excel, Sheets | natif | FUS-01 |
| FUS-02 | Une fusion du fichier se garde                             | Excel, Sheets | natif | FUS-02 |
| FUS-03 | Le même bouton défusionne                                  | Excel         | natif | FUS-03 |

## Volets figés (VOL)

| ID     | Comportement attendu                                                           | Référence     | État  | Test   |
| ------ | ------------------------------------------------------------------------------ | ------------- | ----- | ------ |
| VOL-01 | Figer les volets depuis une cellule fige lignes au-dessus et colonnes à gauche | Excel         | natif | VOL-01 |
| VOL-02 | Les volets figés d'un fichier se gardent                                       | Excel, Sheets | natif | VOL-02 |

## Tri et filtre (TRI)

| ID     | Comportement attendu                                                                          | Référence     | État  | Test   |
| ------ | --------------------------------------------------------------------------------------------- | ------------- | ----- | ------ |
| TRI-01 | Trier par ordre croissant depuis une cellule : la plage est étendue, l'en-tête reste en place | Excel         | natif | TRI-01 |
| TRI-02 | Le bouton Filtre pose un filtre automatique sur la plage de données                           | Excel, Sheets | natif | TRI-02 |
| TRI-03 | Trier par ordre décroissant une colonne de nombres, les lignes suivent                        | Excel, Sheets | natif | TRI-03 |

Dans le classeur Métré et Chiffrage, le tri reste permis dans les feuilles ajoutées et refusé dans les feuilles
tenues par Grolot et le cadre de l'acheteur (CLA-14).

## Annuler et rétablir (ANN)

| ID     | Comportement attendu                                                                                                                                                                                                                                                 | Référence     | État   | Test                                                                                                                                 |
| ------ | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------- | ------ | ------------------------------------------------------------------------------------------------------------------------------------ |
| ANN-01 | Cmd+Z annule la dernière saisie, le fichier enregistré aussi                                                                                                                                                                                                         | Excel, Sheets | natif  | ANN-01                                                                                                                               |
| ANN-02 | Cmd+Maj+Z reçu par la page rétablit                                                                                                                                                                                                                                  | Excel, Sheets | Grolot | ANN-02                                                                                                                               |
| ANN-03 | Cmd+Y rétablit                                                                                                                                                                                                                                                       | Excel, Sheets | natif  | ANN-03                                                                                                                               |
| ANN-04 | Plusieurs Cmd+Z remontent les saisies dans l'ordre                                                                                                                                                                                                                   | Excel, Sheets | natif  | ANN-04                                                                                                                               |
| ANN-05 | Cmd+Z annule une insertion de ligne                                                                                                                                                                                                                                  | Excel, Sheets | Grolot | ANN-05                                                                                                                               |
| ANN-06 | Cmd+Z annule une suppression de colonne                                                                                                                                                                                                                              | Excel, Sheets | natif  | ANN-06                                                                                                                               |
| ANN-07 | Cmd+Z annule un collage                                                                                                                                                                                                                                              | Excel, Sheets | natif  | ANN-07                                                                                                                               |
| ANN-08 | Pendant une saisie, Cmd+Z annule la frappe dans la cellule                                                                                                                                                                                                           | Excel, Sheets | natif  | ANN-08                                                                                                                               |
| ANN-09 | Cmd+Z ne défait que les gestes de l'utilisateur, jamais ce que Grolot ou un autre poste vient d'écrire ; Rétablir reste possible                                                                                                                                     | Sheets        | Grolot | ANN-09 (`test/e2e/grolot-annulation.spec.ts`), `test/unit/grolot-annulation.test.ts`                                                 |
| ANN-10 | Une ligne ou une feuille ajoutée, retirée ou renommée ailleurs reste ; le geste d'ici se défait sur sa ligne, même déplacée, et n'a plus d'effet si elle a disparu                                                                                                   | Grolot        | Grolot | ANN-10 (`test/e2e/grolot-annulation.spec.ts`)                                                                                        |
| ANN-11 | Une ligne insérée ici se retire par Cmd+Z, et ce que Grolot a écrit depuis reste sur sa ligne                                                                                                                                                                        | Sheets        | Grolot | ANN-11 (`test/e2e/grolot-annulation.spec.ts`)                                                                                        |
| ANN-12 | « Ajouter une note » se défait par Cmd+Z ; une ligne vidée que Grolot retire laisse défaire les gestes d'avant                                                                                                                                                       | Sheets        | Grolot | ANN-12 (`test/e2e/grolot-annulation.spec.ts`)                                                                                        |
| ANN-13 | Une case qu'un autre a changée depuis garde ce qu'il a écrit quand Cmd+Z ou Rétablir passe par elle ; le reste du geste (effacement, recopie, fusion, gras) se défait                                                                                                | Sheets        | Grolot | ANN-13 à ANN-15 (`test/e2e/grolot-contenus-recus.spec.ts`)                                                                           |
| ANN-16 | La réponse de Grolot à une saisie (« M2 » écrit « m2 ») se défait avec elle ; une saisie remise par-dessus celle d'un autre lui rend la sienne                                                                                                                       | Grolot        | Grolot | ANN-16, ANN-17 (`test/e2e/grolot-contenus-recus.spec.ts`)                                                                            |
| ANN-18 | Une ligne, une colonne ou une feuille ajoutée ici et remplie ailleurs, des cases triées, décalées ou déplacées parmi lesquelles un autre a écrit : le geste ne se défait plus                                                                                        | Grolot        | Grolot | ANN-18 à ANN-20, ANN-22, ANN-23 (`test/e2e/grolot-contenus-recus.spec.ts`), `test/unit/grolot-contenus-recus.test.ts`                |
| ANN-21 | Une largeur, une hauteur ou une fusion changée ailleurs ne revient pas en arrière par Cmd+Z ; de simples saisies se défont encore                                                                                                                                    | Grolot        | Grolot | ANN-21 (`test/e2e/grolot-contenus-recus.spec.ts`)                                                                                    |
| ANN-25 | Une formule fixe (Ctrl+Maj+Entrée) effacée revient fixe par Cmd+Z, et s'efface de nouveau par Rétablir                                                                                                                                                               | Excel         | Grolot | ETE-02 (`test/e2e/grolot-etendues.spec.ts`)                                                                                          |
| ANN-24 | Une ligne, une colonne ou une feuille supprimée ici puis rendue par Cmd+Z garde ce qu'un autre y avait écrit, même si l'on continue à défaire                                                                                                                        | Grolot        | Grolot | ANN-24 (`test/e2e/grolot-contenus-recus.spec.ts`)                                                                                    |
| ANN-26 | Une formule reçue d'un autre poste se défait et se refait avec le geste d'ici qui l'a suivie, sans revenir à l'ancienne                                                                                                                                              | Grolot        | Grolot | ANN-26 (`test/e2e/grolot-deux-postes.spec.ts`)                                                                                       |
| ANN-27 | Une ligne, une colonne ou une feuille ajoutée ou retirée ailleurs, sur laquelle aucun geste d'ici ne porte, laisse défaire les gestes d'avant, comme une liste de choix reposée par Grolot ; les formules rendues suivent ce qui a bougé                             | Grolot        | Grolot | ANN-27 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-gestes-rejoues.test.ts`, `test/unit/grolot-listes-suivies.test.ts` |
| ANN-28 | Une note changée ailleurs reste quand Cmd+Z défait la valeur ou la note posée ici sur la même case                                                                                                                                                                   | Grolot        | Grolot | ANN-28 (`test/e2e/grolot-deux-postes.spec.ts`)                                                                                       |
| ANN-29 | Une ligne ou une colonne supprimée puis rendue par Cmd+Z dit laquelle elle était : Grolot lui rend sa place dans le fichier de l'acheteur, son ouvrage et ses quantités                                                                                              | Grolot        | Grolot | ANN-29 (`test/e2e/grolot-annulation.spec.ts`), `test/unit/grolot-retraits.test.ts`                                                   |
| ANN-30 | Une ligne ou une colonne ajoutée ou retirée ici se défait et se refait encore après d'autres changements de lignes ou de colonnes dans la même feuille, sous-lignes d'une ligne mère comprises ; une formule qu'ils n'ont fait que décaler se défait comme une autre | Grolot        | Grolot | ANN-30 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-croisements.test.ts`                                               |

## Raccourcis du menu de l'app (APP)

| ID     | Comportement attendu                                     | Référence     | État   | Test   |
| ------ | -------------------------------------------------------- | ------------- | ------ | ------ |
| APP-01 | Cmd+Z (menu Édition) annule la dernière saisie           | Excel, Sheets | Grolot | APP-01 |
| APP-02 | Cmd+Maj+Z (menu Édition) rétablit                        | Excel, Sheets | Grolot | APP-02 |
| APP-03 | Cmd+C puis Cmd+V (menu Édition) copient une plage        | Excel, Sheets | natif  | APP-03 |
| APP-04 | Cmd+X puis Cmd+V (menu Édition) déplacent                | Excel, Sheets | natif  | APP-04 |
| APP-05 | Cmd+A (menu Édition) sélectionne les données             | Excel, Sheets | Grolot | APP-05 |
| APP-06 | Cmd+Z (menu Édition) pendant une saisie annule la frappe | Excel, Sheets | Grolot | APP-06 |

## Rechercher et remplacer (RCH)

| ID     | Comportement attendu                                                  | Référence                          | État  | Test   |
| ------ | --------------------------------------------------------------------- | ---------------------------------- | ----- | ------ |
| RCH-01 | Cmd+F trouve un texte et sélectionne sa cellule                       | Excel, Sheets                      | natif | RCH-01 |
| RCH-02 | Ctrl+H ouvre le remplacement, Remplacer tout change chaque occurrence | Excel (Ctrl+H), Sheets (Cmd+Maj+H) | natif | RCH-02 |

## Redimensionnement (DIM)

| ID     | Comportement attendu                                                                                                                                                         | Référence                   | État   | Test   |
| ------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------- | ------ | ------ |
| DIM-01 | Glisser la bordure d'en-tête élargit la colonne, largeur enregistrée                                                                                                         | Excel, Sheets               | natif  | DIM-01 |
| DIM-02 | Glisser la bordure d'une ligne change sa hauteur, enregistrée                                                                                                                | Excel, Sheets               | natif  | DIM-02 |
| DIM-03 | Double-clic sur la bordure ajuste la colonne au contenu                                                                                                                      | Excel, Sheets               | natif  | DIM-03 |
| DIM-04 | Largeurs et hauteurs d'un fichier se gardent                                                                                                                                 | Excel, Sheets               | natif  | DIM-04 |
| DIM-05 | Un texte saisi coupé par sa voisine de droite élargit sa colonne ; sans voisine il déborde, un nombre élargit toujours                                                       | Sheets (ajustement), Grolot | Grolot | DIM-05 |
| DIM-06 | Remplir la voisine élargit la colonne de gauche ; la largeur s'arrête à 48 caractères, comme les colonnes à la ligne du métreur (jeu d'or), puis le texte revient à la ligne | Grolot                      | Grolot | DIM-06 |

## Masquage (MAS)

| ID     | Comportement attendu                                       | Référence     | État  | Test   |
| ------ | ---------------------------------------------------------- | ------------- | ----- | ------ |
| MAS-01 | Masquer une colonne depuis son en-tête                     | Excel, Sheets | natif | MAS-01 |
| MAS-02 | Masquer une ligne depuis son en-tête                       | Excel, Sheets | natif | MAS-02 |
| MAS-03 | Afficher une colonne masquée en sélectionnant ses voisines | Excel         | natif | MAS-03 |
| MAS-04 | Colonnes et lignes masquées d'un fichier se gardent        | Excel, Sheets | natif | MAS-04 |

## Grille bornée et défilement (GRI)

| ID     | Comportement attendu                                                            | Référence     | État   | Test   |
| ------ | ------------------------------------------------------------------------------- | ------------- | ------ | ------ |
| GRI-01 | Une feuille courte montre 100 lignes et 26 colonnes                             | Sheets        | Grolot | GRI-01 |
| GRI-02 | Défiler à droite s'arrête sur Z, sans rebond                                    | Sheets        | Grolot | GRI-02 |
| GRI-03 | Défiler vers le bas s'arrête au bout ; « Ajouter 10 lignes » agrandit la grille | Sheets        | Grolot | GRI-03 |
| GRI-04 | Cmd+↓ dans une colonne vide va à la dernière ligne de la grille                 | Sheets        | Grolot | GRI-04 |
| GRI-05 | La borne n'est pas écrite dans le fichier                                       | Excel, Sheets | Grolot | GRI-05 |
| GRI-06 | Une feuille plus longue que la borne montre toutes ses données                  | Sheets        | Grolot | GRI-06 |
| GRI-07 | Insérer une colonne agrandit la grille, Z n'est pas perdue                      | Sheets        | Grolot | GRI-07 |

## Aller-retour xlsx (ART)

| ID     | Comportement attendu                                                                                                                  | Référence     | État   | Test                                                                      |
| ------ | ------------------------------------------------------------------------------------------------------------------------------------- | ------------- | ------ | ------------------------------------------------------------------------- |
| ART-01 | Un classeur complet (formats, formules, fusion, volets, masquage, dimensions, deux feuilles) revient identique après une modification | Excel, Sheets | natif  | ART-01                                                                    |
| ART-02 | Un fichier produit par Excel (Excel 12 et 16, Excel pour Mac, Excel Online) revient identique après une saisie                        | Excel         | natif  | ART-02, un scénario par fichier de référence                              |
| ART-03 | Un fichier exporté par Google Sheets revient identique après une saisie                                                               | Sheets        | natif  | ART-03, un scénario par fichier de référence                              |
| ART-04 | Les formules gardent leur écriture (espaces compris) après l'enregistrement                                                           | Excel, Sheets | Grolot | ART-02 (`excel-NumberFormatTests.xlsx`, formules comparées à l'identique) |

## Synchronisation du classeur Métré et Chiffrage (CLA)

| ID     | Comportement attendu                                                                                                                                                                                                                                                                                                                                                                                                                                | Référence                                                                            | État   | Test                                                                                                                                                                                 |
| ------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------ | ------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| CLA-01 | Étude avec une ligne de métré : après « Commencer », le classeur s'ouvre sur le Métré en moins d'une minute, sans boucle ni erreur                                                                                                                                                                                                                                                                                                                  | Grolot                                                                               | Grolot | CLA-01                                                                                                                                                                               |
| CLA-02 | Une saisie dans la feuille libre du classeur est enregistrée dans Grolot                                                                                                                                                                                                                                                                                                                                                                            | Sheets (enregistrement continu)                                                      | Grolot | CLA-02                                                                                                                                                                               |
| CLA-03 | Le classeur reste ouvert du Métré au Chiffrage                                                                                                                                                                                                                                                                                                                                                                                                      | Grolot                                                                               | Grolot | CLA-03                                                                                                                                                                               |
| CLA-04 | Une ligne insérée est enregistrée                                                                                                                                                                                                                                                                                                                                                                                                                   | Sheets                                                                               | Grolot | CLA-04                                                                                                                                                                               |
| CLA-05 | Rouvert, le classeur montre la saisie enregistrée                                                                                                                                                                                                                                                                                                                                                                                                   | Sheets                                                                               | Grolot | CLA-05                                                                                                                                                                               |
| CLA-06 | Ajouter, insérer ou copier une feuille demande d'abord son nom ; Annuler ne crée rien, un nom pris (sans casse) ou interdit est refusé, la feuille est rangée dans l'onglet ouvert                                                                                                                                                                                                                                                                  | Excel (règles du nom), Grolot                                                        | Grolot | CLA-06                                                                                                                                                                               |
| CLA-07 | Le nom des feuilles de l'autre onglet de l'étude est grisé                                                                                                                                                                                                                                                                                                                                                                                          | Grolot                                                                               | Grolot | CLA-07                                                                                                                                                                               |
| CLA-08 | Ouvrir une feuille de l'autre onglet fait suivre l'onglet de l'étude ; revenir rouvre la dernière feuille de l'onglet                                                                                                                                                                                                                                                                                                                               | Grolot                                                                               | Grolot | CLA-08                                                                                                                                                                               |
| CLA-09 | Une colonne élargie à la saisie dans le classeur est enregistrée dans Grolot ; la feuille Métré naît avec une désignation de 48 caractères                                                                                                                                                                                                                                                                                                          | Grolot                                                                               | Grolot | CLA-09                                                                                                                                                                               |
| CLA-10 | Une formule anglaise posée par Grolot ou un agent (point décimal, virgule entre arguments) est lue telle quelle dans l'éditeur français, puis une saisie française se lit toujours en français                                                                                                                                                                                                                                                      | Grolot                                                                               | Grolot | CLA-10                                                                                                                                                                               |
| CLA-11 | Bordures, police, taille, soulignement, barré, alignement vertical et retrait posés dans le classeur sont enregistrés dans Grolot et rendus à la réouverture ; une écriture de Grolot sans style laisse la mise en forme de la case                                                                                                                                                                                                                 | Excel, Sheets                                                                        | Grolot | CLA-11                                                                                                                                                                               |
| CLA-12 | Une note et un lien posés dans le classeur sont enregistrés et rendus ; les retirer les retire de Grolot                                                                                                                                                                                                                                                                                                                                            | Excel, Sheets                                                                        | Grolot | CLA-12                                                                                                                                                                               |
| CLA-13 | Fusions, volets figés et lignes ou colonnes groupées du classeur sont enregistrés et rendus                                                                                                                                                                                                                                                                                                                                                         | Excel, Sheets                                                                        | Grolot | CLA-13                                                                                                                                                                               |
| CLA-14 | Trier, glisser des cellules vers d'autres lignes, couper des lignes entières ou décaler des cellules vers le haut ou le bas est refusé dans le Métré, le Chiffrage et le cadre de l'acheteur, avec son motif ; les feuilles ajoutées gardent tous ces gestes                                                                                                                                                                                        | Grolot                                                                               | Grolot | CLA-14                                                                                                                                                                               |
| CLA-15 | Supprimer le Métré, le Chiffrage ou le cadre de l'acheteur, ou une ligne du Chiffrage liée au métré, est refusé avec le motif de Grolot                                                                                                                                                                                                                                                                                                             | Grolot                                                                               | Grolot | CLA-15                                                                                                                                                                               |
| CLA-16 | Choix et actions du module (sélecteurs, action principale, menu « … ») dans la rangée du titre ; flèches, Entrée et Échap dans leurs menus ; toujours cliquables en lecture seule                                                                                                                                                                                                                                                                   | Grolot                                                                               | Grolot | CLS-MOD (`test/e2e/grolot-classeur-seul.spec.ts`)                                                                                                                                    |
| CLA-17 | Le clic droit sur une case, une plage ou un onglet montre en tête les entrées de Grolot (sous-menus compris), puis le menu de l'éditeur ; sans réponse en 300 ms, le menu de l'éditeur seul                                                                                                                                                                                                                                                         | Excel, Sheets (menu contextuel)                                                      | Grolot | CLS-CTX (`test/e2e/grolot-classeur-seul.spec.ts`)                                                                                                                                    |
| CLA-18 | Les listes de Grolot s'ouvrent par la flèche de la case, valeurs intactes (accents, apostrophes, virgules) ; une liste posée ou changée dans le classeur est enregistrée, une liste reposée à l'identique n'envoie rien                                                                                                                                                                                                                             | Excel, Sheets                                                                        | Grolot | CLS-VAL (`test/e2e/grolot-classeur-seul.spec.ts`), en français et en anglais                                                                                                         |
| CLA-19 | Les fils de commentaires de Grolot s'affichent sur leur case avec auteur et date ; répondre ou résoudre part vers Grolot et s'affiche tout de suite ; modifier ou supprimer un texte de Grolot est remis ; un fil retiré disparaît ; les notes de case et le fichier enregistré n'en gardent rien                                                                                                                                                   | Excel, Sheets (commentaires en fil)                                                  | Grolot | CLS-COM et CLS-COM-2 (`test/e2e/grolot-commentaires.spec.ts`), en français et en anglais                                                                                             |
| CLA-20 | Les feuilles d'un fichier du poste (xlsx, ods) s'ajoutent après celles du classeur avec valeurs, formules, styles, largeurs, hauteurs et fusions ; un nom pris reçoit « (2) » et les formules entre feuilles importées suivent ; Grolot reçoit l'ajout comme un collage ; une annulation les retire ; fichier illisible et lecture seule refusés sans rien ajouter                                                                                  | Excel (Déplacer ou copier vers ce classeur), Sheets (Importer, insérer des feuilles) | Grolot | CLS-IMP et CLS-IMP-2 (`test/e2e/grolot-import.spec.ts`), en français et en anglais                                                                                                   |
| CLA-21 | Grolot sélectionne des lignes entières d'une feuille enregistrée (une plage par suite de lignes), l'ouvre et fait défiler jusqu'à la première, sans rien écrire ; aucune ligne connue : rien ne bouge                                                                                                                                                                                                                                               | Excel, Sheets (Atteindre une plage nommée de plusieurs zones)                        | Grolot | CLS-SEL (`test/e2e/grolot-selection.spec.ts`), en français et en anglais                                                                                                             |
| CLA-22 | Avec une colonne connue de la feuille, Grolot sélectionne seulement la case de cette colonne sur chaque suite de lignes, la première active et à l'écran ; colonne inconnue : lignes entières                                                                                                                                                                                                                                                       | Excel, Sheets (Atteindre une plage nommée de plusieurs zones)                        | Grolot | CLS-SEL (`test/e2e/grolot-selection.spec.ts`), en français et en anglais ; `PontGrolot.selectionner` (`test/unit/grolot-pont.test.ts`)                                               |
| CLA-23 | Une entrée de Grolot cochée porte dans le clic droit la coche de l'éditeur devant son libellé ; les entrées non cochées du même menu ou sous-menu gardent le même retrait                                                                                                                                                                                                                                                                           | Excel, Sheets (option cochée d'un menu)                                              | Grolot | CLS-CTX (`test/e2e/grolot-classeur-seul.spec.ts`) ; entrée cochée (`test/unit/grolot-contexte.test.ts`)                                                                              |
| CLA-24 | Un changement venu de Grolot pendant une saisie attend que la case soit refermée : la valeur validée juste avant et la case ouverte sont enregistrées, chacune sur sa ligne ; elle n'est jamais refermée de force ; la sélection suit ses lignes et ses colonnes ; un autre classeur ouvert entre-temps n'attend pas cette saisie                                                                                                                   | Sheets (saisie à plusieurs)                                                          | Grolot | SAI-01 à SAI-08 (`test/e2e/grolot-saisie-en-cours.spec.ts`), SAI-09 (`test/e2e/grolot-saisie-en-cours.spec.ts`)                                                                      |
| CLA-25 | Rouvert, un classeur sans cadre de l'acheteur ne montre et n'enregistre que ses feuilles : la feuille du fichier vide de départ n'y entre jamais, et celle qu'une ancienne version a enregistrée est retirée si rien n'y est écrit                                                                                                                                                                                                                  | Grolot                                                                               | Grolot | CLA-25 (REO-01 à REO-05 dans l'éditeur seul)                                                                                                                                         |
| CLA-26 | Une note de case du Métré ou du Chiffrage s'ouvre au survol et figure dans le panneau des commentaires, sous l'auteur « Note » ; ce que l'utilisateur écrit porte « Vous »                                                                                                                                                                                                                                                                          | Excel, Sheets (note au survol)                                                       | Grolot | CLS-NOTE (`test/e2e/grolot-commentaires.spec.ts`)                                                                                                                                    |
| CLA-27 | Sans réseau, la barre montre « En attente du réseau » et « Réessayer » ; son infobulle annonce la reprise automatique, pour une saisie à envoyer comme pour une feuille à mettre à jour                                                                                                                                                                                                                                                             | Sheets (hors connexion)                                                              | Grolot | État de l'hôte (`test/unit/grolot-barre-hote.test.ts`)                                                                                                                               |
| CLA-28 | Un changement venu de Grolot s'écrit dans des feuilles en lecture (lecteur, traitement en cours) ou verrouillées par l'acheteur (feuille, structure du classeur) comme dans des feuilles libres ; les protections restent, la barre d'outils ne bouge pas et la saisie reste refusée                                                                                                                                                                | Sheets (lecture seule, document modifié par un autre)                                | Grolot | ECR-01, ECR-02 (`test/e2e/grolot-ecriture.spec.ts`)                                                                                                                                  |
| CLA-29 | Une valeur de Grolot destinée à une case couverte par une fusion y arrive, sans toucher à la case visible                                                                                                                                                                                                                                                                                                                                           | Excel                                                                                | Grolot | ECR-03                                                                                                                                                                               |
| CLA-30 | Un changement de Grolot que l'éditeur n'a pas gardé, même une seule case, ou qui en touche d'autres (en-tête d'un tableau Excel retiré), est signalé à la page hôte (`sheet:error`), qui rouvre la feuille ; d'ici là une saisie part sur sa ligne, et l'annulation reste geste par geste. Sans classeur lié, ou d'un type inconnu, une demande est refusée ; ce qui vise une ligne ou une feuille retirée ici est laissé de côté                   | Grolot                                                                               | Grolot | ECR-04 à ECR-06, ECR-08 à ECR-11, `test/unit/grolot-controle-ecriture.test.ts`, `test/unit/grolot-ordre-ecran.test.ts`                                                               |
| CLA-31 | Une valeur venue de Grolot garde son type : « 01 », « 1-2 » ou « 10% » restent du texte, « =1+1 » aussi, même retouché dans la case ; un nombre et une formule se calculent même dans une colonne au format Texte ; une formule illisible laisse la valeur de Grolot, sans fenêtre d'erreur                                                                                                                                                         | Excel (import), Sheets (valeurs collées)                                             | Grolot | ECR-07, FOR-15, `test/unit/grolot-editeur.test.ts`                                                                                                                                   |
| CLA-32 | Annuler juste après l'ouverture ne défait rien : l'alignement sur le classeur enregistré n'est pas un geste de l'utilisateur                                                                                                                                                                                                                                                                                                                        | Sheets                                                                               | Grolot | OUV-01 (`test/e2e/grolot-ouverture.spec.ts`)                                                                                                                                         |
| CLA-33 | Un fichier qui descend à la dernière ligne possible, ou coloré sur ses 16 384 colonnes, s'ouvre et se met à jour ; au-delà de ce que Grolot garde (200 000 cases), les cases vides sont écartées et la feuille s'arrête à son contenu ; une feuille ouverte qui dépasse ensuite ce nombre n'y perd rien                                                                                                                                             | Sheets (import)                                                                      | Grolot | OUV-02 à OUV-04                                                                                                                                                                      |
| CLA-34 | Une formule qui remplit plusieurs cases (matricielle ou dynamique) garde son étendue à la réouverture, quel que soit l'ordre des cases rendues, et suit ses valeurs quand Grolot les change ; dynamique, elle le reste quand son résultat tient en une case ; gênée par une case prise, elle s'étend dès que la place se libère, dans sa feuille seulement ; une somme posée dessus est juste aussitôt, après une saisie comme après une annulation | Excel (formules dynamiques)                                                          | Grolot | FOR-02 à FOR-04, FOR-08 à FOR-12 (`test/e2e/grolot-formules.spec.ts`), `test/unit/grolot-matrices.test.ts`, `test/unit/grolot-recalcul-etendues.test.ts`                             |
| CLA-35 | Un lien calculé (LIEN_HYPERTEXTE), une liste dont les choix sont calculés ou un texte de formule changé de casse n'empêchent ni d'ouvrir ni d'écrire                                                                                                                                                                                                                                                                                                | Excel                                                                                | Grolot | FOR-01, FOR-06, FOR-07                                                                                                                                                               |
| CLA-36 | Une ligne ou une colonne que Grolot insère ou retire décale une fois les formules des autres feuilles ; la note, la liste de validation et l'image suivent leur case ; une formule sur plusieurs cases traversée garde les siennes (fixe) ou reste à sa place (dynamique) ; les mêmes lignes et colonnes restent figées                                                                                                                             | Excel, Sheets                                                                        | Grolot | FOR-05, MOU-01 à MOU-05 (`test/e2e/grolot-mouvements.spec.ts`), FOR-18, `test/unit/grolot-mouvements.test.ts`                                                                        |
| CLA-37 | Le total d'un tableau Excel (`=SOMME(Tableau[Colonne])`) reste juste quand une insertion de ligne est annulée puis rétablie                                                                                                                                                                                                                                                                                                                         | Excel                                                                                | Grolot | FOR-13, `test/unit/grolot-recalcul-tableaux.test.ts`                                                                                                                                 |
| CLA-38 | Une formule qui cite un nom défini absent du classeur ouvert (fichier de l'acheteur resté sur un autre poste) garde sa valeur enregistrée au lieu de `#NOM?`                                                                                                                                                                                                                                                                                        | Grolot                                                                               | Grolot | FOR-14                                                                                                                                                                               |
| CLA-39 | Une ligne insérée par l'utilisateur pendant que l'éditeur charge une police demandée par Grolot est enregistrée                                                                                                                                                                                                                                                                                                                                     | Sheets                                                                               | Grolot | SAI-10, `test/unit/grolot-polices.test.ts`                                                                                                                                           |
| CLA-40 | Le nouveau résultat d'une formule que personne n'a touchée est enregistré, dans toutes les feuilles : une erreur réparée à l'écran ne bloque plus l'export ; il ne compte pas comme une saisie                                                                                                                                                                                                                                                      | Excel (recalcul), Grolot                                                             | Grolot | CLA-40, RES-01 à RES-11 (`test/e2e/grolot-resultats.spec.ts`), `test/unit/grolot-resultats.test.ts`, `test/unit/grolot-ombre.test.ts`                                                |
| CLA-41 | Nombre, texte, vrai ou faux et erreur écrits par Grolot gardent leur type quelle que soit la langue de l'éditeur                                                                                                                                                                                                                                                                                                                                    | Excel                                                                                | Grolot | ECR-07 en français et en anglais (`test/e2e/grolot-ecriture.spec.ts`), `test/unit/grolot-editeur.test.ts`                                                                            |
| CLA-42 | Une formule dont une fonction en imbrique une autre entre parenthèses se saisit, et un classeur qui la contient s'ouvre                                                                                                                                                                                                                                                                                                                             | Excel, Sheets                                                                        | Grolot | FOR-16 (`test/e2e/grolot-resultats.spec.ts`), `test/unit/grolot-controle-boucle.test.ts`                                                                                             |
| CLA-43 | Une formule que ce poste ne sait pas calculer, mise en gras ou déplacée, garde dans Grolot sa dernière valeur connue                                                                                                                                                                                                                                                                                                                                | Excel                                                                                | Grolot | RES-11 (`test/e2e/grolot-resultats.spec.ts`), `test/unit/grolot-resultats.test.ts`                                                                                                   |
| CLA-44 | Un changement venu de Grolot laisse ouvert le menu du clic droit, et les entrées de Grolot y gardent leur état                                                                                                                                                                                                                                                                                                                                      | Excel                                                                                | Grolot | CLA-44, `test/unit/grolot-contexte.test.ts`                                                                                                                                          |
| CLA-45 | Une feuille ajoutée, rangée ou masquée garde la même place sur tous les postes ; masquée, elle se range ou se crée sans se montrer                                                                                                                                                                                                                                                                                                                  | Sheets                                                                               | Grolot | ORD-01, ORD-02, ORD-05 (`test/e2e/grolot-ordre-feuilles.spec.ts`), `test/unit/grolot-ordre-feuilles.test.ts`                                                                         |
| CLA-46 | Un geste ouvert (« Supprimer la feuille ? », nom d'onglet, glissement) porte sur ce qu'il visait, même si un autre poste change l'ordre des feuilles ou des lignes : le changement attend sa fin                                                                                                                                                                                                                                                    | Sheets                                                                               | Grolot | ORD-04 (`test/e2e/grolot-ordre-feuilles.spec.ts`), `test/unit/grolot-gestes-ouverts.test.ts`, `test/unit/grolot-pont.test.ts`                                                        |
| CLA-47 | Le menu ouvert sur une ligne retirée ailleurs, ou sur un onglet dont le rang change, se ferme                                                                                                                                                                                                                                                                                                                                                       | Sheets                                                                               | Grolot | ORD-03, ORD-06 (`test/e2e/grolot-ordre-feuilles.spec.ts`)                                                                                                                            |
| CLA-48 | Des cases coupées, le bord d'une colonne ou une plage tenus à la souris suivent les lignes et colonnes déplacées ailleurs ; les options d'un collage se ferment                                                                                                                                                                                                                                                                                     | Grolot                                                                               | Grolot | GES-01 à GES-04 (`test/e2e/grolot-gestes-en-cours.spec.ts`), `test/unit/grolot-places-retenues.test.ts`                                                                              |
| CLA-49 | Une hauteur ou une largeur changée est enregistrée sans dériver à l'aller-retour, la taille d'origine se rend ; une ligne ajoutée par Grolot ne prend ni la forme, ni la taille, ni le masquage de sa voisine                                                                                                                                                                                                                                       | Excel                                                                                | Grolot | TAI-01 à TAI-03 (`test/e2e/grolot-tailles.spec.ts`)                                                                                                                                  |
| CLA-50 | Une formule que l'éditeur récrit de lui-même (ligne, colonne ou case déplacée, feuille renommée, Cmd+Z) part comme telle, une formule retapée comme une saisie                                                                                                                                                                                                                                                                                      | Grolot                                                                               | Grolot | RCT-01, RCT-02 (`test/e2e/grolot-recritures.spec.ts`), `test/unit/grolot-recritures.test.ts`                                                                                         |
| CLA-51 | Une feuille se cite dans une formule sous n'importe quel nom : apostrophe, emoji, chiffre en tête, adresse de case, VRAI                                                                                                                                                                                                                                                                                                                            | Excel                                                                                | Grolot | RCT-03 (`test/e2e/grolot-recritures.spec.ts`), `test/unit/grolot-noms-cites.test.ts`                                                                                                 |
| CLA-52 | Une formule sur plusieurs cases n'a qu'une étendue à l'écran, celle de Grolot : corrigée après une ligne ajoutée ici, rétrécie, rendue simple ou à référence perdue                                                                                                                                                                                                                                                                                 | Grolot                                                                               | Grolot | ETE-01 (`test/e2e/grolot-etendues.spec.ts`), `test/unit/grolot-matrices.test.ts`                                                                                                     |
| CLA-53 | Une formule étendue et les gestes de l'autre poste (ligne ajoutée, valeur sur son passage, effacement, retour en arrière) donnent la même étendue sur tous les postes et en base                                                                                                                                                                                                                                                                    | Grolot                                                                               | Grolot | ETE-03 (`test/e2e/grolot-deux-postes.spec.ts`)                                                                                                                                       |
| CLA-54 | Des postes qui travaillent en même temps, gestes tirés au sort, finissent avec la même feuille à l'écran et en base ; à un poste, tout se défait et se refait                                                                                                                                                                                                                                                                                       | Grolot                                                                               | Grolot | PAR-01, PAR-02 (`test/e2e/grolot-deux-postes.spec.ts`)                                                                                                                               |
| CLA-55 | Une formule sur plusieurs cases garde son contenu dans toutes les langues et au format Texte, quand son étendue change, se recopie, se défait ou se rouvre                                                                                                                                                                                                                                                                                          | Excel                                                                                | Grolot | FOR-18, ETE-05, ETE-07 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-editeur.test.ts`                                                                                   |
| CLA-56 | Des formules étendues qui se disputent des cases ont le même gagnant sur tous les postes, après une annulation et à la réouverture ; celle qui n'a pas la place reste sur sa case                                                                                                                                                                                                                                                                   | Excel                                                                                | Grolot | ETE-06, ETE-08 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-recalcul-etendues.test.ts`, `test/unit/grolot-saisie-etendues.test.ts`                                     |
| CLA-57 | L'étendue d'une formule est la même à l'écran et en base après chaque geste, à un ou plusieurs postes : ligne ajoutée au-dessus, copie annulée puis rétablie, recopie, formules tapées ailleurs au même moment, case que deux formules se passent                                                                                                                                                                                                   | Grolot                                                                               | Grolot | ETE-09, ETE-10 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-ombre.test.ts`, `test/unit/grolot-formules-volatiles.test.ts`, `test/unit/grolot-recopie-matrices.test.ts` |
| CLA-58 | Une case qu'une formule étendue remplit se lit seule comme avec les autres, et la formule, même gênée ou réduite un moment à une valeur, suit toujours ses lignes, ses colonnes et ses sources                                                                                                                                                                                                                                                      | Excel                                                                                | Grolot | ETE-12, ETE-13 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-cases-suivantes.test.ts`, `test/unit/grolot-matrices.test.ts`                                              |
| CLA-59 | Une formule étendue dont une fonction est inconnue garde son erreur ou sa valeur de repli après une annulation ; ce qui la lit est enregistré avec la même erreur sur tous les postes                                                                                                                                                                                                                                                               | Excel                                                                                | Grolot | ETE-14 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-fonctions-inconnues.test.ts`, `test/unit/grolot-references.test.ts`                                                |
| CLA-60 | Une saisie est enregistrée quel que soit ce qui a été annulé avant elle autour d'une formule gênée                                                                                                                                                                                                                                                                                                                                                  | Grolot                                                                               | Grolot | `test/unit/grolot-fiches-etendues.test.ts`, PAR-01 et PAR-02 (`test/e2e/grolot-deux-postes.spec.ts`)                                                                                 |
| CLA-61 | Un total posé sur une partie d'une formule étendue change quand elle est effacée, remplacée ou réduite                                                                                                                                                                                                                                                                                                                                              | Excel                                                                                | Grolot | ETE-15 (`test/e2e/grolot-deux-postes.spec.ts`), `test/unit/grolot-cases-suivantes.test.ts`                                                                                           |

Mise en forme enregistrée (clé `s` d'une case) : `b`, `i`, `u` (`true` ou `double`), `st`, `color`, `fill`, `fs`,
`fn`, `nf`, `ha`, `va` (`top`, `center`, `bottom`), `wrap`, `indent` et `bd` (côtés `t`, `b`, `l`, `r`, chacun
`[trait, couleur]`). Une clé n'est écrite que si elle diffère du défaut du classeur. Traits : `thin`, `medium`,
`thick`, `dashed`, `dotted`, `double`, `hair`, `mediumDashed`, `dashDot`, `mediumDashDot`, `dashDotDot`,
`mediumDashDotDot`, `slantDashDot`. Un classeur enregistré avant la lecture complète (aucune bordure, police,
fusion, note, lien, volet, groupe ni liste enregistré) garde à l'ouverture la mise en forme de son fichier, qui est
ensuite envoyée à Grolot.

Une formule qui remplit plusieurs cases porte aussi `mat` dans `s` : `3x1` (lignes x colonnes) pour une formule
matricielle, dont l'étendue ne bouge pas, `3x1d` pour une formule dynamique, dont l'étendue suit le résultat. Les
autres cases sont enregistrées avec leur valeur et la même formule, sans `mat` ; l'ouverture les laisse à la formule.
Un classeur enregistré sans `mat` garde l'étendue de son fichier. L'API fait suivre `mat` et les volets quand Grolot
insère ou retire des lignes ou des colonnes sans tableur ouvert (décision API du 18 décembre 2026, point 1).

Résultats recalculés (`cellules.resultats`) : après une saisie, une demande de Grolot ou une ouverture, le tableur rend
les formules dont le résultat n'est plus celui que Grolot connaît, à part des saisies (`cellules.ecrire`). `f` et `m` n'y
figurent que pour les cases d'une formule qui remplit plusieurs cases et vient de changer de taille, même pendant une
saisie ailleurs (décision API du 18 décembre 2026, point 24) ; la première case remplacée par Grolot vide les autres. Deux
nombres égaux à 1e-9 près sont le même résultat ; une case vide et un 0 n'en sont pas un. Une erreur que le tableur seul
produit ne remplace pas la valeur enregistrée : `#NAME?` (fonction qu'il ne connaît pas), et `#REF!` quand le poste n'a pas
le fichier d'origine, sauf si la formule, ou une de celles qu'elle lit, contient elle-même `#REF!`
(`referencesPerdues`, `lib/grolot/references.ts`). Une mise en forme ou une ligne insérée renvoie alors le résultat que Grolot garde (`tenus` dans
`lib/grolot/ombre.ts`), pas l'erreur affichée. Une formule de tableau croisé dans un classeur sans tableau croisé montre sa valeur enregistrée.
Limite sans le fichier d'origine : une formule qui masque elle-même l'erreur (`=SIERREUR(INDIRECT(…);0)`) rend son repli.
Une valeur logique est enregistrée `VRAI` ou `FAUX`, et une erreur en anglais (`#VALUE!`), quelle que soit la langue de
l'éditeur. Quand le moteur change de version, l'API refait son jeu de référence (`calcul_du_tableur.json`, décision API du
18 décembre 2026, point 26).

Noms de feuilles (`lib/grolot/noms.ts`) : un envoi donne d'abord les renommages, dans un ordre où aucun nom n'est encore
porté chez Grolot, puis les feuilles ajoutées, puis les cases. Une opération de cellules dont les formules citent des
feuilles porte `noms`, du nom cité vers l'identifiant de la feuille : quand un autre poste a donné le même nom, l'écran
garde le sien jusqu'à la réponse de Grolot, et la formule vise quand même la bonne feuille. L'API ne garde pas `noms`, et
un résultat rendu avec un autre nom de feuille ne change pas la formule enregistrée.

Part intacte d'une case (`r`, `Ombre.ecriture`) : chaque geste renvoie toute la case. `r: 'contenu'` dit que l'utilisateur
n'en a changé que la mise en forme, ou que l'éditeur y a récrit la formule (ligne insérée, feuille renommée) ;
`r: 'forme'`, qu'une saisie garde la mise en forme, la note et le lien de la case. Quand un autre poste a changé cette part
entre-temps, l'API garde la sienne et rend la case ; l'étendue d'une formule (`mat`) suit toujours sa formule. Elle
n'enregistre pas `r`. Une formule n'est récrite par l'éditeur que si elle est exactement celle que donnent les lignes, les
colonnes et les feuilles changées ici (`Reecriture`) : retapée vers d'autres cases, c'est une saisie. Seuls `s`, `n` ou `h` qui ont changé sont redits.

Ordre des feuilles (`lib/grolot/ordre-feuilles.ts`) : une feuille ajoutée ou déplacée porte `position` et `apres_feuille`,
l'identifiant de celle qui la précède à l'écran (vide pour la première) ; un glissement donne une opération. Grolot rend
`position`, le rang enregistré, que l'écran prend sans le renvoyer.

Gestes ouverts (`lib/grolot/gestes-ouverts.ts`) : l'éditeur retient une feuille ou une ligne par sa place tant qu'une fenêtre,
un nom d'onglet ou un glissement est ouvert. Une demande de Grolot qui change ces places attend la fin du geste, comme elle
attend celle d'une saisie ; au bout d'une minute, `sheet:busy:error`, et la page la renouvelle.

Annulation (`lib/grolot/annulation.ts`) : une écriture de Grolot n'entre pas dans les gestes que Cmd+Z défait. Elle les efface
si elle déplace des lignes, des colonnes ou des feuilles, ou renomme une feuille ; deux exceptions se défont comme un geste
d'ici, sans rien enlever à personne : la ligne que l'utilisateur ajoute par la page (`decaler`, que l'API ne garde pas au
journal) et le retrait de lignes ou de colonnes vides.

Listes de validation (`validations` de la feuille et de `feuille.modifier`) : `[{ l1, c1, l2, c2, valeurs }]`, plages
en identifiants de lignes et de colonnes comme les fusions, comparées par leur sens (mêmes cases, mêmes valeurs dans
le même ordre). Seules les listes sont lues et posées ; les autres validations du fichier restent en place. Une
liste qui porte une valeur avec une virgule, ou de plus de 255 caractères en ligne, est posée en tableau de
constantes (`{"…","…"}`), que l'éditeur lit mais qu'Excel peut refuser à l'ouverture du fichier exporté.

Fils de commentaires (`host:comments`) : la source reste Grolot. Chaque commentaire de Grolot porte sa marque
(`grolot:fil:<id>`, réponses `grolot:reponse:<id>`) ; il n'est jamais lu comme une note `n`, est posé sans historique
d'annulation et retiré du fichier enregistré. Une case ne porte qu'un commentaire dans l'éditeur, comme dans Excel :
un fil dont la case porte une note, ou un autre fil, n'est pas montré. En lecture seule, l'éditeur montre les fils
sans proposer de réponse ni de résolution.

## Écarts trouvés

Aucun écart ouvert.

Écarts corrigés : ANN-02 et APP-02 (Cmd+Maj+Z), REC-04 et REC-05 (Cmd+D, Cmd+R), CC-09 (Cmd+Maj+V, qui colle
le texte du presse-papiers comme une saisie) et REC-08 (seuil de la poignée) dans `lib/grolot/` ; APP-01, APP-05
et APP-06 dans le menu Édition de l'app de bureau, qui rejoue la touche de l'entrée dans le cadre du tableur au
focus. APP-03 et APP-04 n'étaient pas des écarts : Couper, Copier et Coller du menu marchent dès que l'app est
active, ce que le banc ne faisait pas avant de cliquer. ART-04 dans `lib/grolot/formules-partagees.ts` : le moteur écrit
les formules partagées par blocs de 64 x 64 cellules et reconstruisait sans espaces la formule de chaque bloc décalé ;
elle reprend le texte d'origine, références décalées comprises. CLA-34 dans `lib/grolot/recalcul-etendues.ts` : le
moteur oubliait de recalculer ce qui lit les cases gagnées ou perdues par une formule dynamique, et une formule
réduite à une case ne s'étendait plus. Annuler ou rétablir rendait aussi des cases fausses ou `#SPILL!`, et une
formule gênée s'étendait dans la feuille où une valeur venait de changer. CLA-55 dans `lib/grolot/formules.ts`
(`enReposant`), `lib/grolot/recopie-matrices.ts` et `lib/grolot/annulation-matrices.ts` : le moteur relisait la formule
qu'il repose comme une saisie dans la langue de l'éditeur ; en français, `=SEQUENCE(A1;2;0,5)` disparaissait quand sa
taille changeait, et une formule matricielle fixe à plusieurs arguments ne se recopiait pas. CLA-56 dans
`lib/grolot/recalcul-etendues.ts` et `lib/grolot/saisie-etendues.ts` : une étendue qui se récrivait laissait passer une
autre formule gênée entre deux cases, le gagnant d'une case disputée dépendait de l'ordre des saisies, une annulation ne
rendait pas sa place à une formule tapée ailleurs, et une formule tapée sans place dans l'étendue d'une autre la
remplaçait ; validée par Ctrl+Maj+Entrée, une somme se répétait sur toutes ses cases. INS-12 dans
`lib/grolot/etendues-traversees.ts` : le moteur refusait une ligne au milieu de toute étendue, donc dans un tableau dont
une colonne se calcule par `=A2:A200*B2:B200`. CLA-57 dans `lib/grolot/ombre.ts`, `lib/grolot/recopie-matrices.ts`,
`lib/grolot/formules-volatiles.ts` et `lib/grolot/pose-matricielles.ts` : une formule récrite par l'éditeur partait sans son
étendue, une copie rétablie ne suivait plus son résultat, la recopie figeait la formule, et une case passée d'une formule à
une autre restait vide en base. CLA-58 dans `lib/grolot/cases-suivantes.ts` et `lib/grolot/matrices.ts` : une somme sur une
partie d'une étendue avait une saisie de retard, une formule gênée ne suivait plus les lignes ajoutées, et une formule
réduite à une valeur ne s'étendait plus après réouverture. CLA-59 dans `lib/grolot/fonctions-inconnues.ts` et
`lib/grolot/ombre.ts` : l'annulation vidait la formule, et une somme reçue avec elle était enregistrée à 0. CLA-60 dans
`lib/grolot/fiches-etendues.ts` : l'annulation rendait un registre des formules gênées plus ancien que la feuille, et la
saisie suivante s'interrompait. INS-12 aussi dans `lib/grolot/contenus-recus.ts` : une ligne rendue par une annulation au
milieu d'une étendue tapée ailleurs laissait une formule en trop sous elle. ANN-27 dans `lib/grolot/listes-suivies.ts` et
`lib/grolot/gestes-suivis.ts` : une liste de choix reposée par Grolot, ou un défilement noté avec une saisie, effaçait toute
la pile. ANN-29 dans `lib/grolot/retraits.ts` : une ligne rendue revenait sous un nouvel identifiant que Grolot ne
reconnaissait pas. ANN-30 dans `lib/grolot/croisements.ts`, `lib/grolot/gestes-suivis.ts` et `lib/grolot/application.ts` :
supprimer une ligne mère, dont Grolot retire alors les sous-lignes, effaçait la pile, et une formule tapée ici puis décalée
passait pour écrite ailleurs. Reste sans annulation un ajout de plusieurs lignes entre lesquelles Grolot en glisse une.
ANN-26 dans `lib/grolot/contenus-recus.ts` : rétablir une suppression restait sans effet quand une formule
reçue lisait la ligne. CLA-61 dans `lib/grolot/cases-suivantes.ts` : le moteur vidait les cases remplies sans prévenir ce qui
les lit. CLA-37 dans
`lib/grolot/recalcul-tableaux.ts` : le moteur gardait l'étendue du tableau d'avant l'annulation. FOR-16 dans `lib/grolot/controle-boucle.ts` : le contrôle des
références circulaires du moteur s'arrêtait sur une formule dont une fonction en imbrique une autre entre parenthèses
(`=(ARRONDI(SI(A1>0;A1;(A1+2));A1))`) ; elle ne pouvait pas être saisie et empêchait un classeur de Grolot de s'ouvrir.
CLA-51 dans `lib/grolot/noms-cites.ts` : le moteur citait sans guillemets une feuille dont le nom porte une apostrophe ou un
emoji, et sa formule devenait `#NOM?`. ANN-25 dans `lib/grolot/annulation-matrices.ts` et `lib/grolot/annulation.ts` : il
reposait une étendue fixe comme une étendue qui suit son résultat, et pouvait jeter le geste à rétablir. CC-10 dans `lib/grolot/etendues-deplacees.ts` : couper une
case d'une formule étendue emportait la formule, la copier écrasait la case au-dessus de la destination, et couper sa
première case laissait les autres à l'ancienne place. CLA-01 dans la
webapp : l'éditeur de réserve ne se
charge plus en même temps que celui du classeur.
