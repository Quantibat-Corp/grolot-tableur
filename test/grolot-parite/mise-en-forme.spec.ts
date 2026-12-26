// Fusion, volets figés, tri et filtre, rechercher, redimensionnement et masquage
// (docs/grolot/parite-tableur.md, familles FUS, VOL, TRI, RCH, DIM, MAS).
import { expect, test } from './banc';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité', 'Prix'],
      ['Peinture', 6, 20],
      ['Enduit', 4, 10],
      ['Toile', 2, 30],
    ],
  },
];

test.describe('Fusion', () => {
  test('FUS-01 Fusionner et centrer une plage, enregistré dans le fichier', async ({ banc }) => {
    const e = await banc.ouvrir('Fusion', [
      {
        nom: 'Feuil1',
        lignes: [
          ['Lot 1 Peinture', null, null],
          [1, 2, 3],
        ],
      },
    ]);
    const t0 = Date.now();
    await e.selectionner('A1:C1');
    await e.frame.locator('#slot-btn-merge button').first().click();
    await e.page.waitForTimeout(500);
    expect(await e.fusions()).toEqual(['A1:C1']);
    expect((await banc.relire(e, t0)).feuille().fusions).toEqual(['A1:C1']);
  });

  test('FUS-02 Une fusion du fichier se garde après une modification', async ({ banc }) => {
    const e = await banc.ouvrir('FusionGardee', [
      {
        nom: 'Feuil1',
        lignes: [
          ['Titre', null],
          ['a', 'b'],
        ],
        fusions: ['A1:B1'],
      },
    ]);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.taper('c');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().fusions).toEqual(['A1:B1']);
  });

  test('FUS-03 Défusionner retire la fusion', async ({ banc }) => {
    const e = await banc.ouvrir('Defusion', [
      {
        nom: 'Feuil1',
        lignes: [
          ['Titre', null],
          ['a', 'b'],
        ],
        fusions: ['A1:B1'],
      },
    ]);
    const t0 = Date.now();
    await e.cliquer('A1');
    await e.frame.locator('#slot-btn-merge button').first().click();
    await e.page.waitForTimeout(500);
    expect((await banc.relire(e, t0)).feuille().fusions).toEqual([]);
  });
});

test.describe('Volets figés', () => {
  test('VOL-01 Figer les volets depuis une cellule fige les lignes au-dessus et les colonnes à gauche', async ({
    banc,
  }) => {
    const e = await banc.ouvrir('Figer', base);
    const t0 = Date.now();
    await e.menu({ cellule: 'B2' }, 'Figer les volets');
    await e.cliquer('C3');
    await e.taper('25');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().figees).toEqual({ lignes: 1, colonnes: 1 });
  });

  test('VOL-02 Les volets figés d’un fichier se gardent', async ({ banc }) => {
    const e = await banc.ouvrir('FigerGarde', [{ ...base[0], figer: { lignes: 1, colonnes: 0 } }]);
    const t0 = Date.now();
    await e.cliquer('B3');
    await e.taper('5');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().figees).toEqual({ lignes: 1, colonnes: 0 });
  });
});

test.describe('Tri et filtre', () => {
  test('TRI-01 Trier par ordre croissant depuis une cellule : la ligne d’en-tête reste en place', async ({ banc }) => {
    const e = await banc.ouvrir('Tri', base);
    const t0 = Date.now();
    await e.menuChemin({ cellule: 'A3' }, ['Trier', 'Croissant']);
    const f = (await banc.relire(e, t0)).feuille();
    expect(['A1', 'A2', 'A3', 'A4'].map((r) => f.cellules.get(r)?.valeur)).toEqual([
      'Désignation',
      'Enduit',
      'Peinture',
      'Toile',
    ]);
    expect(f.cellules.get('B2')?.valeur).toBe(4);
  });

  test('TRI-02 Le bouton Filtre pose un filtre automatique sur les données', async ({ banc }) => {
    const e = await banc.ouvrir('Filtre', base);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.frame.locator('.btn-autofilter').filter({ visible: true }).first().click();
    await e.page.waitForTimeout(500);
    expect((await banc.relire(e, t0)).feuille().filtre).toBe('A1:C4');
  });

  test('TRI-03 Trier par ordre décroissant une colonne de nombres', async ({ banc }) => {
    const e = await banc.ouvrir('TriDecroissant', base);
    const t0 = Date.now();
    await e.menuChemin({ cellule: 'C2' }, ['Trier', 'Décroissant']);
    const f = (await banc.relire(e, t0)).feuille();
    expect(['C2', 'C3', 'C4'].map((r) => f.cellules.get(r)?.valeur)).toEqual([30, 20, 10]);
    expect(f.cellules.get('A2')?.valeur).toBe('Toile');
  });
});

test.describe('Rechercher et remplacer', () => {
  test('RCH-01 Cmd+F trouve un texte et sélectionne sa cellule', async ({ banc }) => {
    const e = await banc.ouvrir('Rechercher', base);
    await e.cliquer('A1');
    await e.touche('ControlOrMeta+f');
    await e.page.waitForTimeout(500);
    await e.taper('Toile');
    await e.touche('Enter');
    await e.page.waitForTimeout(500);
    expect(await e.celluleActive()).toBe('A4');
    await e.touche('Escape');
  });

  test('RCH-02 Ctrl+H ouvre le remplacement, Remplacer tout change chaque occurrence', async ({ banc }) => {
    const e = await banc.ouvrir('Remplacer', [{ nom: 'Feuil1', lignes: [['Lot'], ['Peinture A'], ['Peinture B']] }]);
    const t0 = Date.now();
    await e.cliquer('A1');
    // Excel pour Mac : Ctrl+H (Cmd+H masque l'application sur macOS).
    await e.touche('Control+h');
    await e.page.waitForTimeout(600);
    // Saisie au clavier dans les champs, comme l'utilisateur.
    await e.frame.getByPlaceholder('Rechercher', { exact: true }).filter({ visible: true }).first().click();
    await e.taper('Peinture');
    await e.frame.getByPlaceholder('Remplacer par', { exact: true }).filter({ visible: true }).first().click();
    await e.taper('Lasure');
    // La recherche se lance après la frappe : on attend qu'elle ait trouvé les deux occurrences.
    await e.page.waitForTimeout(1000);
    await e.frame.locator('#search-adv-replace-all').click();
    await expect.poll(() => e.affichees('A2:A3'), { timeout: 5_000 }).toEqual([['Lasure A'], ['Lasure B']]);
    await e.touche('Escape');
    const f = (await banc.relire(e, t0)).feuille();
    expect([f.cellules.get('A2')?.valeur, f.cellules.get('A3')?.valeur]).toEqual(['Lasure A', 'Lasure B']);
  });
});

test.describe('Redimensionnement', () => {
  test('DIM-01 Glisser la bordure d’en-tête élargit la colonne, largeur enregistrée', async ({ banc }) => {
    const e = await banc.ouvrir('Largeur', base);
    const avant = await e.largeur('B');
    const t0 = Date.now();
    const bord = await e.pointEntete('B', 'bord');
    await e.glisser(bord, { x: bord.x + 80, y: bord.y });
    const apres = await e.largeur('B');
    expect(apres).toBeGreaterThan(avant + 5);
    const largeur = (await banc.relire(e, t0)).feuille().colonnes.get('B')?.largeur ?? 0;
    expect(Math.abs(largeur - apres)).toBeLessThan(1);
  });

  test('DIM-02 Glisser la bordure d’une ligne change sa hauteur, enregistrée', async ({ banc }) => {
    const e = await banc.ouvrir('Hauteur', base);
    const t0 = Date.now();
    const bord = await e.pointEntete('3', 'bord');
    await e.glisser(bord, { x: bord.x, y: bord.y + 30 });
    const apres = await e.hauteur(3);
    expect(apres).toBeGreaterThan(25);
    const hauteur = (await banc.relire(e, t0)).feuille().lignes.get(3)?.hauteur ?? 0;
    expect(Math.abs(hauteur - apres)).toBeLessThan(1);
  });

  test('DIM-03 Double-clic sur la bordure ajuste la colonne à son contenu', async ({ banc }) => {
    const e = await banc.ouvrir('Ajuster', [
      { nom: 'Feuil1', lignes: [['Fourniture et pose de plaques de plâtre hydrofuges']] },
    ]);
    const avant = await e.largeur('A');
    const bord = await e.pointEntete('A', 'bord');
    await e.page.mouse.dblclick(bord.x, bord.y);
    await e.page.waitForTimeout(500);
    expect(await e.largeur('A')).toBeGreaterThan(avant * 2);
  });

  test('DIM-04 Largeurs et hauteurs d’un fichier se gardent', async ({ banc }) => {
    const e = await banc.ouvrir('DimensionsGardees', [{ ...base[0], largeurs: { A: 32, C: 14 }, hauteurs: { 1: 30 } }]);
    const t0 = Date.now();
    await e.cliquer('B2');
    await e.taper('7');
    await e.touche('Enter');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.colonnes.get('A')?.largeur).toBeCloseTo(32, 0);
    expect(f.colonnes.get('C')?.largeur).toBeCloseTo(14, 0);
    expect(f.lignes.get(1)?.hauteur).toBeCloseTo(30, 0);
  });

  test('DIM-05 Un texte saisi coupé par sa voisine élargit sa colonne, largeur enregistrée', async ({ banc }) => {
    const e = await banc.ouvrir('LargeurSaisie', base);
    const avant = await e.largeur('A');
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.taper('Fourniture et pose de plaques de plâtre');
    await e.touche('Enter');
    await expect.poll(() => e.largeur('A'), { timeout: 5_000 }).toBeGreaterThan(avant * 2);
    const largeur = (await banc.relire(e, t0)).feuille().colonnes.get('A')?.largeur ?? 0;
    expect(largeur).toBeGreaterThan(30);
  });

  test('DIM-06 Remplir la voisine élargit la colonne de gauche ; au-delà de 48 caractères, retour à la ligne', async ({
    banc,
  }) => {
    const e = await banc.ouvrir('LargeurVoisine', [
      {
        nom: 'Feuil1',
        lignes: [
          ['Enduit de lissage sur murs', null],
          ['x'.repeat(70), null],
        ],
      },
    ]);
    const avant = await e.largeur('A');
    const t0 = Date.now();
    await e.cliquer('B1');
    await e.taper('m2');
    await e.touche('Enter');
    await expect.poll(() => e.largeur('A'), { timeout: 5_000 }).toBeGreaterThan(avant * 1.5);
    await e.cliquer('B2');
    await e.taper('m2');
    await e.touche('Enter');
    const aLaLigne = () =>
      e.frame.evaluate(() => !!(window as any).Asc.editor.wb.getWorksheet().model.getCell3(1, 0).getAlign()?.getWrap());
    await expect.poll(aLaLigne, { timeout: 5_000 }).toBe(true);
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.colonnes.get('A')?.largeur ?? 0).toBeGreaterThan(47);
    expect(f.colonnes.get('A')?.largeur ?? 0).toBeLessThan(50);
  });
});

test.describe('Masquage', () => {
  test('MAS-01 Masquer une colonne depuis son en-tête', async ({ banc }) => {
    const e = await banc.ouvrir('MasquerColonne', base);
    const t0 = Date.now();
    await e.menu({ entete: 'B' }, 'Masquer');
    expect(await e.masquee('B')).toBe(true);
    expect((await banc.relire(e, t0)).feuille().colonnes.get('B')?.masquee).toBe(true);
  });

  test('MAS-02 Masquer une ligne depuis son en-tête', async ({ banc }) => {
    const e = await banc.ouvrir('MasquerLigne', base);
    const t0 = Date.now();
    await e.menu({ entete: '3' }, 'Masquer');
    expect((await banc.relire(e, t0)).feuille().lignes.get(3)?.masquee).toBe(true);
  });

  test('MAS-03 Afficher une colonne masquée en sélectionnant ses voisines', async ({ banc }) => {
    const e = await banc.ouvrir('AfficherColonne', [{ ...base[0], masquees: { colonnes: ['B'] } }]);
    const t0 = Date.now();
    await e.cliquerEntete('A');
    await e.cliquerEntete('C', { maj: true });
    await e.menu({ entete: 'C' }, 'Afficher');
    expect(await e.masquee('B')).toBe(false);
    expect((await banc.relire(e, t0)).feuille().colonnes.get('B')?.masquee ?? false).toBe(false);
  });

  test('MAS-04 Une colonne masquée d’un fichier le reste après une modification', async ({ banc }) => {
    const e = await banc.ouvrir('MasqueGarde', [{ ...base[0], masquees: { colonnes: ['C'], lignes: [4] } }]);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.taper('Lasure');
    await e.touche('Enter');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.colonnes.get('C')?.masquee).toBe(true);
    expect(f.lignes.get(4)?.masquee).toBe(true);
  });
});
