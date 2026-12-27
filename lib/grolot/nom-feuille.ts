// Nom des feuilles ajoutées : ajouter, insérer ou dupliquer une feuille demande d'abord son nom. Sans nom saisi,
// aucune feuille n'est créée. Le nom suit les règles d'Excel et reste unique sans tenir compte de la casse
// (décision Grolot du 8 décembre 2026, docs/decisions/2026-12-08-classeur-feuilles-focus-et-agents.md).

const MARQUE = Symbol.for('grolot.nom-feuille');
const LONGUEUR_MAX = 31;
const INTERDITS = /[\\/?*[\]:]/;

/** Motif du refus d'un nom, ou null s'il convient. */
export function motifNom(saisi: string, existants: string[]): string | null {
  const nom = saisi.trim();
  if (!nom) return 'Nom requis.';
  if (nom.length > LONGUEUR_MAX) return `${LONGUEUR_MAX} caractères au plus.`;
  if (INTERDITS.test(nom)) return 'Caractères interdits : \\ / ? * [ ] :';
  if (nom.startsWith("'") || nom.endsWith("'")) return 'Pas d’apostrophe au début ni à la fin.';
  const bas = nom.toLocaleLowerCase('fr');
  if (existants.some((existant) => existant.toLocaleLowerCase('fr') === bas)) return 'Une feuille porte déjà ce nom.';
  return null;
}

const CSS = `
#grolot-nom-feuille { position: fixed; inset: 0; z-index: 10001; display: flex; align-items: center;
  justify-content: center; background: rgba(0, 0, 0, .2); font: 12px Arial, Helvetica, sans-serif; color: #444; }
#grolot-nom-feuille form { width: 320px; box-sizing: border-box; padding: 16px; background: #fff;
  border: 1px solid #cbcbcb; border-radius: 4px; box-shadow: 0 6px 24px rgba(0, 0, 0, .18);
  display: flex; flex-direction: column; gap: 8px; }
#grolot-nom-feuille label { font-weight: bold; }
#grolot-nom-feuille input { height: 26px; box-sizing: border-box; padding: 0 6px; border: 1px solid #cfcfcf;
  border-radius: 2px; font: 13px Arial, Helvetica, sans-serif; color: #222; }
#grolot-nom-feuille input:focus { outline: 2px solid #3f7c5f; outline-offset: -1px; border-color: #3f7c5f; }
#grolot-nom-feuille input[aria-invalid="true"] { border-color: #c0392b; }
#grolot-nom-feuille .motif { min-height: 16px; color: #c0392b; }
#grolot-nom-feuille .actions { display: flex; justify-content: flex-end; gap: 8px; }
#grolot-nom-feuille button { height: 26px; padding: 0 12px; border: 1px solid #cfcfcf; border-radius: 2px;
  background: #fff; cursor: pointer; font: 12px Arial, Helvetica, sans-serif; color: #444; }
#grolot-nom-feuille button[type="submit"] { background: #3f7c5f; border-color: #3f7c5f; color: #fff; font-weight: bold; }
#grolot-nom-feuille button[type="submit"]:disabled { opacity: .45; cursor: default; }
`;

/** Le nom d'une feuille à ajouter ou à copier est-il en cours de frappe ? */
export const nomDemande = (doc: Document): boolean => Boolean(doc.getElementById('grolot-nom-feuille'));

/** Demande le nom d'une feuille ; null si l'utilisateur annule. */
export function demanderNom(doc: Document, existants: string[]): Promise<string | null> {
  if (!doc.getElementById('grolot-nom-feuille-style')) {
    const style = doc.createElement('style');
    style.id = 'grolot-nom-feuille-style';
    style.textContent = CSS;
    doc.head.appendChild(style);
  }
  doc.getElementById('grolot-nom-feuille')?.remove();
  const fond = doc.createElement('div');
  fond.id = 'grolot-nom-feuille';
  fond.innerHTML = `<form role="dialog" aria-modal="true" aria-labelledby="grolot-nom-feuille-libelle" novalidate>
    <label id="grolot-nom-feuille-libelle" for="grolot-nom-feuille-champ">Nom de la feuille</label>
    <input id="grolot-nom-feuille-champ" type="text" autocomplete="off" maxlength="${LONGUEUR_MAX + 10}">
    <div class="motif" aria-live="polite"></div>
    <div class="actions"><button type="button" data-action="annuler">Annuler</button>
    <button type="submit" disabled>Ajouter</button></div></form>`;
  doc.body.appendChild(fond);
  const formulaire = fond.querySelector('form') as HTMLFormElement;
  const champ = fond.querySelector('input') as HTMLInputElement;
  const motif = fond.querySelector('.motif') as HTMLElement;
  const valider = fond.querySelector('button[type="submit"]') as HTMLButtonElement;
  const actif = doc.activeElement as HTMLElement | null;
  return new Promise((fin) => {
    const terminer = (nom: string | null) => {
      fond.remove();
      actif?.focus?.();
      fin(nom);
    };
    // Le motif s'affiche dès qu'un nom est saisi ; un champ vide garde seulement le bouton désactivé.
    const controler = () => {
      const refus = motifNom(champ.value, existants);
      valider.disabled = refus !== null;
      const visible = champ.value.trim() ? refus : null;
      motif.textContent = visible ?? '';
      champ.setAttribute('aria-invalid', visible ? 'true' : 'false');
      return refus;
    };
    champ.addEventListener('input', controler);
    formulaire.addEventListener('submit', (event) => {
      event.preventDefault();
      if (controler() === null) terminer(champ.value.trim());
    });
    fond.querySelector('[data-action="annuler"]')?.addEventListener('click', () => terminer(null));
    fond.addEventListener('keydown', (event) => {
      event.stopPropagation();
      if (event.key === 'Escape') terminer(null);
    });
    fond.addEventListener('mousedown', (event) => {
      if (event.target === fond) terminer(null);
    });
    champ.focus();
  });
}

function nomsDuClasseur(api: any): string[] {
  const noms: string[] = [];
  for (let index = 0; index < api.asc_getWorksheetsCount(); index += 1) noms.push(api.asc_getWorksheetName(index));
  return noms;
}

/** Remplace l'ajout, l'insertion et la copie de feuille de l'interface par une demande de nom. */
export class NomFeuille {
  private essais = 0;

  constructor(private doc: Document) {}

  installer(win: any): boolean {
    const api = win?.Asc?.editor;
    if (!api?.asc_addWorksheet) {
      if (win && (this.essais += 1) <= 40) setTimeout(() => this.installer(win), 250);
      return false;
    }
    if (api[MARQUE]) return true;
    api[MARQUE] = true;
    const ajouter = api.asc_addWorksheet;
    const inserer = api.asc_insertWorksheet;
    const copier = api.asc_copyWorksheet;
    const doc = this.doc;
    const nommer = async (combien: number): Promise<string[] | null> => {
      const noms: string[] = [];
      for (let index = 0; index < combien; index += 1) {
        const nom = await demanderNom(doc, [...nomsDuClasseur(api), ...noms]);
        if (nom === null) return null;
        noms.push(nom);
      }
      return noms;
    };
    // Une écriture par l'API de construction (alignement sur Grolot, macro) donne déjà son nom : elle passe.
    const programme = () => api.evalCommand === true;
    api.asc_addWorksheet = function (this: any, nomPropose: string, ...reste: any[]) {
      if (programme()) return ajouter.call(this, nomPropose, ...reste);
      void nommer(1).then((noms) => noms && ajouter.call(this, noms[0], ...reste));
    };
    if (typeof inserer === 'function') {
      api.asc_insertWorksheet = function (this: any, proposes: string[] | string, ...reste: any[]) {
        if (programme()) return inserer.call(this, proposes, ...reste);
        const liste = Array.isArray(proposes) ? proposes : [proposes];
        void nommer(liste.length).then(
          (noms) => noms && inserer.call(this, Array.isArray(proposes) ? noms : noms[0], ...reste),
        );
      };
    }
    if (typeof copier === 'function') {
      // asc_copyWorksheet(position, noms, feuilles) : un nom par feuille copiée.
      api.asc_copyWorksheet = function (this: any, position: number, proposes: string[] | string, ...reste: any[]) {
        if (programme()) return copier.call(this, position, proposes, ...reste);
        const liste = Array.isArray(proposes) ? proposes : [proposes];
        void nommer(liste.length).then(
          (noms) => noms && copier.call(this, position, Array.isArray(proposes) ? noms : noms[0], ...reste),
        );
      };
    }
    return true;
  }
}
