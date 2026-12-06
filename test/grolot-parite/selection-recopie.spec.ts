// Sélection et poignée de recopie (docs/grolot/parite-tableur.md, familles SEL et REC).
import { ecart, expect, test } from './banc';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité', 'Prix', 'Total'],
      ['Enduit', 4, 10, { f: 'B2*C2' }],
      ['Peinture', 6, 20],
      ['Toile', 2, 30],
      ['Bande', 1, 5],
    ],
  },
];

test.describe('Sélection', () => {
  test('SEL-01 Un clic sur l’en-tête sélectionne toute la colonne', async ({ banc }) => {
    const e = await banc.ouvrir('SelColonne', base);
    await e.cliquerEntete('B');
    expect(await e.selection()).toMatch(/^B1:B\d{4,}$/);
  });

  test('SEL-02 Maj+clic étend la sélection depuis la cellule active', async ({ banc }) => {
    const e = await banc.ouvrir('SelMaj', base);
    await e.cliquer('A2');
    await e.cliquer('C4', { maj: true });
    expect(await e.selection()).toBe('A2:C4');
    expect(await e.celluleActive()).toBe('A2');
  });

  test('SEL-03 Cmd+clic ajoute une seconde plage à la sélection', async ({ banc }) => {
    const e = await banc.ouvrir('SelMultiple', base);
    await e.cliquer('A2');
    const p = await e.point('C4');
    await e.page.keyboard.down('Meta');
    await e.page.mouse.click(p.x, p.y);
    await e.page.keyboard.up('Meta');
    const plages = await e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.selectionRange.ranges.length);
    expect(plages).toBe(2);
  });

  test('SEL-04 Maj+Espace sélectionne la ligne, Ctrl+Espace la colonne', async ({ banc }) => {
    const e = await banc.ouvrir('SelEspace', base);
    await e.cliquer('B3');
    await e.touche('Shift+Space');
    expect(await e.selection()).toMatch(/^A3:[A-Z]+3$/);
    await e.cliquer('B3');
    await e.touche('Control+Space');
    expect(await e.selection()).toMatch(/^B1:B\d{4,}$/);
  });

  test('SEL-05 Glisser à la souris sélectionne une plage', async ({ banc }) => {
    const e = await banc.ouvrir('SelGlisser', base);
    await e.selectionner('B2:D4');
    expect(await e.selection()).toBe('B2:D4');
  });
});

test.describe('Poignée de recopie', () => {
  test('REC-01 Deux nombres glissés à la poignée prolongent la série', async ({ banc }) => {
    const e = await banc.ouvrir('RecSerie', [{ nom: 'Feuil1', lignes: [['N°'], [1], [2]] }]);
    const t0 = Date.now();
    await e.selectionner('A2:A3');
    await e.glisser(await e.point('A3', 'coin'), await e.pointRecopie('A6'));
    const f = (await banc.relire(e, t0)).feuille();
    expect(['A4', 'A5', 'A6'].map((r) => f.cellules.get(r)?.valeur)).toEqual([3, 4, 5]);
  });

  test('REC-02 Une formule glissée à la poignée suit ses références', async ({ banc }) => {
    const e = await banc.ouvrir('RecFormule', base);
    const t0 = Date.now();
    await e.cliquer('D2');
    await e.glisser(await e.point('D2', 'coin'), await e.pointRecopie('D5'));
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('D4')?.formule).toBe('B4*C4');
    expect(f.cellules.get('D5')?.valeur).toBe(5);
  });

  test('REC-03 Double-clic sur la poignée remplit jusqu’au bout des données voisines', async ({ banc }) => {
    const e = await banc.ouvrir('RecDoubleClic', base);
    const t0 = Date.now();
    await e.cliquer('D2');
    const p = await e.point('D2', 'coin');
    await e.page.mouse.dblclick(p.x, p.y);
    await e.page.waitForTimeout(400);
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('D5')?.formule).toBe('B5*C5');
    expect(f.cellules.get('D6')?.valeur ?? null).toBeNull();
  });

  test('REC-04 Cmd+D recopie la cellule du haut dans la sélection', async ({ banc }) => {
    ecart('REC-04', 'P2', 'Cmd+D (et Ctrl+D) ne recopient pas vers le bas.');
    const e = await banc.ouvrir('RecCmdD', base);
    const t0 = Date.now();
    await e.selectionner('D2:D5');
    await e.touche('Meta+d');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('D3')?.formule).toBe('B3*C3');
    expect(f.cellules.get('D5')?.formule).toBe('B5*C5');
  });

  test('REC-05 Cmd+R recopie la cellule de gauche dans la sélection', async ({ banc }) => {
    ecart('REC-05', 'P2', 'Cmd+R ne recopie pas vers la droite.');
    const e = await banc.ouvrir('RecCmdR', base);
    const t0 = Date.now();
    await e.selectionner('D2:E2');
    await e.touche('Meta+r');
    expect((await banc.relire(e, t0)).feuille().cellules.get('E2')?.formule).toBe('C2*D2');
  });

  test('REC-06 Un texte terminé par un nombre s’incrémente : Lot 1, Lot 2, Lot 3', async ({ banc }) => {
    const e = await banc.ouvrir('RecTexte', [{ nom: 'Feuil1', lignes: [['Lot'], ['Lot 1']] }]);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.glisser(await e.point('A2', 'coin'), await e.pointRecopie('A4'));
    const f = (await banc.relire(e, t0)).feuille();
    expect(['A3', 'A4'].map((r) => f.cellules.get(r)?.valeur)).toEqual(['Lot 2', 'Lot 3']);
  });

  test('REC-07 Un nombre seul glissé à la poignée est recopié tel quel, comme Excel', async ({ banc }) => {
    const e = await banc.ouvrir('RecCopie', [{ nom: 'Feuil1', lignes: [['Prix'], [12.5]] }]);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.glisser(await e.point('A2', 'coin'), await e.pointRecopie('A4'));
    const f = (await banc.relire(e, t0)).feuille();
    expect(['A3', 'A4'].map((r) => f.cellules.get(r)?.valeur)).toEqual([12.5, 12.5]);
  });

  test('REC-08 La poignée lâchée au milieu d’une cellule la remplit', async ({ banc }) => {
    ecart('REC-08', 'P3', 'lâchée au milieu de la cellule, la poignée s’arrête à la cellule d’avant ; il faut aller vers son bas.');
    const e = await banc.ouvrir('RecSeuil', [{ nom: 'Feuil1', lignes: [['N°'], [1], [2]] }]);
    await e.selectionner('A2:A3');
    await e.glisser(await e.point('A3', 'coin'), await e.point('A6'));
    expect(await e.affiche('A6')).toBe('5');
  });
});
