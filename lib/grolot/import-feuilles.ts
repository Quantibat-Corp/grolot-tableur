// Import de feuilles : les feuilles d'un fichier du poste (xlsx, xls, ods) ajoutées au classeur ouvert.
//
//   sheet:import { bytes, fileName } -> sheet:imported { feuilles: [id…] } ou sheet:import:error { message }.
//
// Le fichier est lu par le convertisseur de l'éditeur (x2t, comme à l'ouverture), puis ses feuilles sont collées
// après les feuilles existantes par le geste de l'éditeur qui déplace des feuilles d'un autre classeur (contenu
// copié feuille par feuille, puis collé ; les formules entre ces feuilles suivent leurs nouveaux noms) : valeurs,
// formules, styles, largeurs, hauteurs et fusions suivent, et le pont les envoie comme tout ajout de l'utilisateur
// (feuille.creer, puis lignes, colonnes et cellules). La première feuille ajoutée s'ouvre.

import { prepareSpreadsheetBytes } from '../converter';
import { poserEnAnglais } from './formules';
import { retirerLesNoms } from './noms-definis';

/** Formats lus. */
export const FORMATS_IMPORT = ['xlsx', 'xls', 'ods'] as const;
/** Longueur maximale d'un nom de feuille (Excel). */
const LONGUEUR_NOM = 31;
const ATTENTE_COLLAGE = 30_000;
const SONDE_COLLAGE = 50;

export const FICHIER_ILLISIBLE = 'Fichier illisible.';
export const FORMAT_REFUSE = 'Format non pris en charge.';
export const LECTURE_SEULE = 'Classeur en lecture seule.';
export const CLASSEUR_PROTEGE = 'Classeur protégé.';
export const CLASSEUR_NON_LIE = 'Aucun classeur ouvert.';
export const IMPORT_INTERROMPU = 'Import interrompu.';

/** Refus d'un import, au message montré tel quel par l'hôte. */
export class ErreurImport extends Error {}

/** Ce que l'import demande au classeur lié : ses changements envoyés, l'identifiant d'une feuille, son ouverture. */
export interface ClasseurImport {
  estLie(): boolean;
  /** Envoie tout de suite les changements faits dans l'éditeur. */
  vider(): void;
  /** Identifiant de Grolot de la feuille de l'éditeur `wsId`, une fois envoyée. */
  idFeuille(wsId: string): string | undefined;
  /** Ouvre la feuille `wsId` comme un clic sur son onglet (sheet:shown suit). */
  montrer(wsId: string): void;
}

/** Noms donnés aux feuilles importées : celui du fichier, suivi de « (2) », « (3) »… s'il est déjà pris. */
export function nomsLibres(noms: string[], pris: string[]): string[] {
  const occupes = new Set(pris.map((nom) => nom.toLocaleLowerCase()));
  return noms.map((nom) => {
    let libre = nom.slice(0, LONGUEUR_NOM);
    for (let rang = 2; occupes.has(libre.toLocaleLowerCase()); rang++) {
      const suffixe = ` (${rang})`;
      libre = nom.slice(0, LONGUEUR_NOM - suffixe.length) + suffixe;
    }
    occupes.add(libre.toLocaleLowerCase());
    return libre;
  });
}

const citer = (nom: string) => `'${nom.replace(/'/g, "''")}'`;
const CARACTERE_DE_NOM = /[\p{L}\p{N}_.\\]/u;

/**
 * Texte d'une formule (sans « = ») dont les références aux feuilles renommées (`renommages`, clé en minuscules)
 * visent leur nouveau nom ; textes entre guillemets, tableaux et classeurs externes (entre crochets) inchangés.
 */
export function renommerFeuilles(formule: string, renommages: Map<string, string>): string {
  const renommer = (nom: string) => renommages.get(nom.toLocaleLowerCase());
  let sortie = '';
  let i = 0;
  while (i < formule.length) {
    const car = formule[i];
    if (car === '"') {
      let fin = i + 1;
      while (fin < formule.length && !(formule[fin] === '"' && formule[fin + 1] !== '"'))
        fin += formule[fin] === '"' ? 2 : 1;
      sortie += formule.slice(i, fin + 1);
      i = fin + 1;
    } else if (car === '[') {
      let fin = i;
      for (let profondeur = 0; fin < formule.length; fin++) {
        if (formule[fin] === '[') profondeur++;
        else if (formule[fin] === ']' && --profondeur === 0) break;
      }
      sortie += formule.slice(i, fin + 1);
      i = fin + 1;
    } else if (car === "'") {
      let fin = i + 1;
      while (fin < formule.length && !(formule[fin] === "'" && formule[fin + 1] !== "'"))
        fin += formule[fin] === "'" ? 2 : 1;
      const nom = formule.slice(i + 1, fin).replace(/''/g, "'");
      const parties = nom.split(':');
      const nouveaux = parties.map((partie) => renommer(partie) ?? partie);
      const change = formule[fin + 1] === '!' && nouveaux.some((n, rang) => n !== parties[rang]);
      sortie += change ? citer(nouveaux.join(':')) : formule.slice(i, fin + 1);
      i = fin + 1;
    } else if (CARACTERE_DE_NOM.test(car)) {
      let fin = i;
      while (fin < formule.length && (CARACTERE_DE_NOM.test(formule[fin]) || formule[fin] === ':')) fin++;
      const mot = formule.slice(i, fin);
      const parties = mot.split(':');
      const nouveaux = parties.map((partie) => renommer(partie) ?? partie);
      const change = formule[fin] === '!' && formule[i - 1] !== ']' && nouveaux.some((n, rang) => n !== parties[rang]);
      sortie += change ? citer(nouveaux.join(':')) : mot;
      i = fin;
    } else {
      sortie += car;
      i++;
    }
  }
  return sortie;
}

/** Formules de la feuille `ws` (classeur à part) réécrites vers les feuilles renommées. */
function renommerReferences(win: any, ws: any, renommages: Map<string, string>): void {
  const reecrites: { ligne: number; colonne: number; formule: string }[] = [];
  const lignes = ws.getRowsCount();
  const colonnes = ws.getColsCount();
  if (!lignes || !colonnes) return;
  ws.getRange3(0, 0, lignes - 1, colonnes - 1)._foreachNoEmpty((cell: any) => {
    const formule = cell.getFormula?.() || '';
    if (!formule || cell.getFormulaParsed?.()?.getArrayFormulaRef?.()) return;
    const nouvelle = renommerFeuilles(formule, renommages);
    if (nouvelle !== formule) reecrites.push({ ligne: cell.nRow, colonne: cell.nCol, formule: nouvelle });
  });
  for (const { ligne, colonne, formule } of reecrites) {
    poserEnAnglais(win, ws.getRange3(ligne, colonne, ligne, colonne), `=${formule}`);
  }
}

/** Octets reçus de l'hôte (Uint8Array ou ArrayBuffer). */
function octetsDe(valeur: unknown): Uint8Array | null {
  if (valeur instanceof Uint8Array) return valeur;
  if (valeur instanceof ArrayBuffer) return new Uint8Array(valeur);
  if (ArrayBuffer.isView(valeur)) return new Uint8Array(valeur.buffer, valeur.byteOffset, valeur.byteLength);
  return null;
}

export class ImportFeuilles {
  constructor(
    private classeur: ClasseurImport,
    private fenetre: () => any,
    private lectureSeule: () => boolean,
  ) {}

  /** Ajoute les feuilles du fichier et rend leurs identifiants de Grolot ; rien n'est ajouté en cas de refus. */
  async importer(payload: Record<string, any>): Promise<string[]> {
    const octets = octetsDe(payload.bytes);
    const nomFichier = String(payload.fileName || '');
    const format = nomFichier.split('.').pop()?.toLowerCase() ?? '';
    if (!(FORMATS_IMPORT as readonly string[]).includes(format)) throw new ErreurImport(FORMAT_REFUSE);
    if (!octets?.length) throw new ErreurImport(FICHIER_ILLISIBLE);
    const win = this.fenetre();
    const api = win?.Asc?.editor;
    if (!api || !this.classeur.estLie()) throw new ErreurImport(CLASSEUR_NON_LIE);
    this.verifierEdition(api);

    const modele = api.wbModel;
    const source = await this.lire(win, octets, nomFichier, format, () =>
      modele.aWorksheets.map((ws: any) => ws.getName()),
    );
    // Le fichier a pu être lu pendant que le classeur passait en lecture seule.
    this.verifierEdition(api);
    if (api.isCellEdited) api.asc_closeCellEditor?.();
    this.classeur.vider();

    const avant = new Set<unknown>(modele.aWorksheets);
    api.wb.pasteSheets(source.contenus, modele.aWorksheets.length, source.noms);
    const ajoutees = await this.attendreAjout(modele, avant, source.noms.length);

    this.classeur.vider();
    this.classeur.montrer(String(ajoutees[0].getId()));
    return ajoutees.map((ws) => this.classeur.idFeuille(String(ws.getId()))).filter((id): id is string => Boolean(id));
  }

  private verifierEdition(api: any): void {
    if (this.lectureSeule() || api.canEdit?.() === false) throw new ErreurImport(LECTURE_SEULE);
    if (api.asc_isProtectedWorkbook?.()) throw new ErreurImport(CLASSEUR_PROTEGE);
  }

  /**
   * Feuilles du fichier, lues dans un classeur à part que l'éditeur ne montre pas, renommées d'après les noms `pris`
   * du classeur ouvert (les formules entre elles suivent), puis copiées comme pour un collage.
   */
  private async lire(
    win: any,
    octets: Uint8Array,
    nomFichier: string,
    format: string,
    pris: () => string[],
  ): Promise<{ noms: string[]; contenus: string[] }> {
    const source = { noms: [] as string[], contenus: [] as string[] };
    try {
      const prepare = await prepareSpreadsheetBytes(octets, nomFichier, format);
      const converti = await win.AscCommon.x2t.convertToBin(prepare.data, 'import', prepare.fileType);
      const classeur = new win.AscCommonExcel.Workbook(undefined, undefined, false);
      classeur.DrawingDocument = win.Asc.editor.wbModel.DrawingDocument;
      classeur.setCommonIndexObjectsFrom(win.Asc.editor.wbModel);
      const lecteur = new win.AscCommonExcel.BinaryFileReader(true);
      win.AscFormat.ExecuteNoHistory(() =>
        win.AscCommonExcel.executeInR1C1Mode(false, () => lecteur.Read(converti.binary, classeur)),
      );
      // La copie écrit le thème du classeur et lit la langue et les macros de son API : lu comme un collage, le
      // classeur n'a ni l'un ni l'autre ; il prend ceux de l'éditeur, où ses feuilles vont.
      classeur.theme ??= win.Asc.editor.wbModel.theme;
      classeur.clrSchemeMap ??= win.Asc.editor.wbModel.clrSchemeMap;
      classeur.oApi = win.Asc.editor;
      const lues: any[] = classeur.aWorksheets ?? [];
      source.noms = nomsLibres(
        lues.map((ws) => ws.getName()),
        pris(),
      );
      const renommages = new Map<string, string>();
      lues.forEach((ws, rang) => {
        if (ws.getName() !== source.noms[rang]) renommages.set(ws.getName().toLocaleLowerCase(), source.noms[rang]);
      });
      const copie = win.AscCommonExcel.g_clipboardExcel.copyProcessor;
      win.AscFormat.ExecuteNoHistory(() => {
        retirerLesNoms(win, classeur);
        lues.forEach((ws, rang) => ws.setName(source.noms[rang]));
        // Lues comme un collage, les formules gardent le nom des feuilles du fichier : sans ce renommage, une
        // référence à « Métré » viserait la feuille Métré du classeur ouvert plutôt que « Métré (2) » importée.
        if (renommages.size) for (const ws of lues) renommerReferences(win, ws, renommages);
        for (const ws of lues) {
          classeur.nActive = ws.getIndex();
          source.contenus.push(copie.getBinaryForCopy(ws, null, null, true, true));
        }
      });
    } catch {
      throw new ErreurImport(FICHIER_ILLISIBLE);
    }
    if (!source.noms.length || source.contenus.some((c) => typeof c !== 'string')) {
      throw new ErreurImport(FICHIER_ILLISIBLE);
    }
    return source;
  }

  /** Le collage charge d'abord les polices des feuilles : il se termine plus tard. */
  private async attendreAjout(modele: any, avant: Set<unknown>, nombre: number): Promise<any[]> {
    const limite = Date.now() + ATTENTE_COLLAGE;
    for (;;) {
      const ajoutees = (modele.aWorksheets as any[]).filter((ws) => !avant.has(ws));
      if (ajoutees.length >= nombre) return ajoutees;
      if (Date.now() > limite) throw new ErreurImport(IMPORT_INTERROMPU);
      await new Promise((fin) => setTimeout(fin, SONDE_COLLAGE));
    }
  }
}
