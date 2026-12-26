// Formules et recalcul, saisies en français comme dans Excel FR (docs/grolot/parite-tableur.md, famille FOR).
import { expect, test } from './banc';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité', 'Prix', 'Total'],
      ['Enduit', 4, 10],
      ['Peinture', 6, 20],
      ['Toile', 2, 30],
    ],
  },
];

test.describe('Formules et recalcul', () => {
  test('FOR-01 Une formule saisie au clavier calcule et s’enregistre', async ({ banc }) => {
    const e = await banc.ouvrir('Formule', base);
    const t0 = Date.now();
    await e.cliquer('D2');
    await e.taper('=B2*C2');
    await e.touche('Enter');
    expect(await e.affiche('D2')).toBe('40');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('D2')?.formule).toBe('B2*C2');
    expect(f.cellules.get('D2')?.valeur).toBe(40);
  });

  test('FOR-02 Modifier une source recalcule les formules qui en dépendent', async ({ banc }) => {
    const e = await banc.ouvrir('Recalcul', [
      {
        nom: 'Feuil1',
        lignes: [
          ['Quantité', 'Prix', 'Total'],
          [4, 10, { f: 'A2*B2' }],
        ],
      },
    ]);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.taper('5');
    await e.touche('Enter');
    expect(await e.affiche('C2')).toBe('50');
    expect((await banc.relire(e, t0)).feuille().cellules.get('C2')?.valeur).toBe(50);
  });

  test('FOR-03 Les fonctions s’écrivent en français : =SOMME(D2:D4)', async ({ banc }) => {
    const e = await banc.ouvrir('Somme', base);
    const t0 = Date.now();
    await e.cliquer('B5');
    await e.taper('=SOMME(B2:B4)');
    await e.touche('Enter');
    // Le recalcul suit la validation : la valeur affichée peut arriver un instant après.
    await expect.poll(() => e.affiche('B5'), { timeout: 5_000 }).toBe('12');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('B5')?.formule).toBe('SUM(B2:B4)');
  });

  test('FOR-04 Le séparateur d’arguments français est le point-virgule : =SI(B2>5;"oui";"non")', async ({ banc }) => {
    const e = await banc.ouvrir('Si', base);
    const t0 = Date.now();
    await e.cliquer('E3');
    await e.taper('=SI(B3>5;"oui";"non")');
    await e.touche('Enter');
    expect(await e.affiche('E3')).toBe('oui');
    expect((await banc.relire(e, t0)).feuille().cellules.get('E3')?.formule).toBe('IF(B3>5,"oui","non")');
  });

  test('FOR-05 Les décimales d’une formule s’écrivent avec une virgule : =B2*1,2', async ({ banc }) => {
    const e = await banc.ouvrir('VirguleFormule', base);
    const t0 = Date.now();
    await e.cliquer('E2');
    await e.taper('=B2*1,2');
    await e.touche('Enter');
    expect(await e.affiche('E2')).toBe('4,8');
    expect((await banc.relire(e, t0)).feuille().cellules.get('E2')?.formule).toBe('B2*1.2');
  });

  test('FOR-06 F4 rend une référence absolue pendant la saisie', async ({ banc }) => {
    const e = await banc.ouvrir('F4', base);
    const t0 = Date.now();
    await e.cliquer('E2');
    await e.taper('=C2');
    await e.touche('F4');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().cellules.get('E2')?.formule).toBe('$C$2');
  });

  test('FOR-07 Un clic sur une cellule pendant la saisie insère sa référence', async ({ banc }) => {
    const e = await banc.ouvrir('ClicReference', base);
    const t0 = Date.now();
    await e.cliquer('D3');
    await e.taper('=');
    await e.cliquer('B3');
    await e.taper('*');
    await e.cliquer('C3');
    await e.touche('Enter');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('D3')?.formule).toBe('B3*C3');
    expect(f.cellules.get('D3')?.valeur).toBe(120);
  });

  test('FOR-08 La division par zéro affiche #DIV/0!', async ({ banc }) => {
    const e = await banc.ouvrir('DivZero', base);
    await e.cliquer('E2');
    await e.taper('=B2/0');
    await e.touche('Enter');
    expect(await e.affiche('E2')).toBe('#DIV/0!');
  });

  test('FOR-09 Une formule vers une autre feuille calcule et suit son nom', async ({ banc }) => {
    const e = await banc.ouvrir('AutreFeuille', [
      { nom: 'Métré', lignes: [['Quantité'], [12]] },
      {
        nom: 'Chiffrage',
        lignes: [
          ['Quantité', 'Prix', 'Total'],
          [null, 3],
        ],
      },
    ]);
    await e.touche('Escape');
    // La formule est saisie sur la feuille active (la première), vers la seconde.
    const t0 = Date.now();
    await e.cliquer('B2');
    await e.taper('=A2*Chiffrage!B2');
    await e.touche('Enter');
    expect(await e.affiche('B2')).toBe('36');
    const f = (await banc.relire(e, t0)).feuille('Métré');
    expect(f.cellules.get('B2')?.formule).toBe('A2*Chiffrage!B2');
  });

  test('FOR-10 Somme automatique : la plage au-dessus est proposée', async ({ banc }) => {
    const e = await banc.ouvrir('SommeAuto', base);
    const t0 = Date.now();
    await e.cliquer('B5');
    await e.outil('id-toolbar-btn-insertformula');
    await e.touche('Enter');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('B5')?.formule).toBe('SUM(B2:B4)');
  });

  test('FOR-11 ARRONDI et MOYENNE en français', async ({ banc }) => {
    const e = await banc.ouvrir('Arrondi', base);
    const t0 = Date.now();
    await e.cliquer('E2');
    await e.taper('=ARRONDI(MOYENNE(C2:C4)/7;2)');
    await e.touche('Enter');
    expect(await e.affiche('E2')).toBe('2,86');
    expect((await banc.relire(e, t0)).feuille().cellules.get('E2')?.formule).toBe('ROUND(AVERAGE(C2:C4)/7,2)');
  });

  test('FOR-12 Une formule tapée très vite est validée par Entrée', async ({ banc }) => {
    const e = await banc.ouvrir('Frappe rapide', base);
    const t0 = Date.now();
    for (let tour = 0; tour < 5; tour++) {
      for (const ligne of [2, 3, 4]) {
        await e.cliquer(`D${ligne}`);
        await e.taper(`=B${ligne}*C${ligne}`, 15);
        await e.touche('Enter');
        expect(await e.affiche(`D${ligne}`)).toBe(String([40, 120, 60][ligne - 2]));
      }
    }
    expect((await banc.relire(e, t0)).feuille().cellules.get('D4')?.formule).toBe('B4*C4');
  });
});
