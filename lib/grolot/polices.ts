// Polices d'une écriture de Grolot, chargées avant elle. L'éditeur attendrait une police neuve au milieu de l'écriture :
// une ligne insérée ou une valeur saisie par l'utilisateur à ce moment-là passerait pour un effet de cette écriture, et
// ne partirait jamais vers Grolot.

/** Une police qui ne vient pas ne retient pas l'écriture : l'éditeur la remplace. */
const LIMITE = 5_000;

export function chargerPolices(win: any, cellules: { s?: { fn?: string } | null }[]): Promise<void> {
  const noms = [...new Set(cellules.flatMap(({ s }) => (s?.fn ? [s.fn] : [])))];
  if (!noms.length) return Promise.resolve();
  return new Promise((fin) => {
    const limite = setTimeout(fin, LIMITE);
    win.AscCommon.g_font_loader.LoadFonts(noms, () => {
      clearTimeout(limite);
      fin();
    });
  });
}
