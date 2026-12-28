import type { Browser, Frame, Page, TestInfo } from '@playwright/test';
import {
  envoyees,
  FICHIER_VIDE,
  feuilleNeuve,
  lierA,
  ouvrir,
  point,
  reponse,
  viderRecus,
  type Feuille,
} from './grolot-hote';
import { L0Collector } from './l0';

/**
 * Plusieurs postes sur un même classeur : ce que l'un envoie s'enregistre dans la base et part aux autres. Quel que soit le
 * geste, la base et tous les écrans montrent les mêmes cases, et un écran qui reçoit ne renvoie jamais une saisie.
 */

type Case = { t: string; v: string; f?: string; s: Record<string, unknown>; n: string; h: string };
type FeuilleDeBase = { id: string; nom: string; lignes: string[]; colonnes: string[]; cases: Map<string, Case> };
export type Operation = Record<string, any> & { op: string };

/** Une feuille : par adresse, « =FORMULE→valeur », la valeur ou la note. */
export type Photo = { nom: string; cases: Record<string, string> };

const VIDE: Case = { t: 's', v: '', s: {}, n: '', h: '' };
const adresse = (ligne: number, colonne: number) => String.fromCharCode(65 + colonne) + (ligne + 1);

/**
 * Même écriture pour la base et pour l'éditeur : préfixes d'Excel, apostrophes et derniers chiffres mis à part. Une formule
 * sur plusieurs cases dit son étendue : perdue par la base, elle ne se verrait qu'au prochain calcul d'un classeur rouvert.
 */
function montrer({ f, v, n, s }: { f?: string; v: string; n?: string; s?: Record<string, unknown> }): string {
  const nombre = /^-?\d+(\.\d+)?(e[+-]\d+)?$/i.test(v) ? String(Math.round(Number(v) * 1e6) / 1e6) : v;
  const formule = f
    ?.replace(/^=/, '')
    .replace(/_xlfn\.(_xlws\.)?/gi, '')
    .replace(/'([^']+)'!/g, '$1!');
  const etendue = s?.mat && !/^1x1d?$/.test(String(s.mat)) ? ` {${s.mat}}` : '';
  const contenu = formule ? `=${formule.toUpperCase()}${etendue}→${nombre}` : nombre;
  return [contenu, s?.b ? 'gras' : '', n ? `note ${n}` : ''].filter(Boolean).join(' ');
}

/** Deux feuilles « A » et « B » : nombres en A, textes en B, formules en D qui lisent toutes la feuille « A ». */
export function depart(): Feuille[] {
  return ['A', 'B'].map((nom, position) => {
    const cases: Record<string, Record<string, unknown>> = {};
    for (let i = 1; i <= 6; i += 1) {
      cases[`${i}:1`] = { t: 'n', v: String(i * 10) };
      cases[`${i}:2`] = { v: `${nom}${i}` };
    }
    const lue = nom === 'B' ? 'A!' : '';
    for (let i = 1; i <= 4; i += 1) cases[`${i}:4`] = { t: 'n', v: String(i * 20), f: `=${lue}A${i}*2` };
    cases['6:4'] = { t: 'n', v: '210', f: `=SUM(${lue}A1:A6)` };
    return feuilleNeuve(nom, nom.toLowerCase(), position, cases, { lignes: 10, colonnes: 5 });
  });
}

/** Classeur enregistré par Grolot, réduit à l'ordre des lignes, des colonnes et au contenu des cases. */
export class Base {
  private feuilles: FeuilleDeBase[];

  constructor(depuis: Feuille[]) {
    this.feuilles = depuis.map(({ id, nom, lignes, colonnes, cellules }) => ({
      id,
      nom,
      lignes: lignes.map((ligne) => ligne.id),
      colonnes: colonnes.map((colonne) => colonne.id),
      cases: new Map(cellules.map(({ l, c, ...contenu }) => [`${l}|${c}`, { ...VIDE, ...contenu }])),
    }));
  }

  /** Enregistre ces opérations, et les rend telles que l'API les donne aux autres postes. */
  appliquer(operations: Operation[]): Operation[] {
    return operations.map((operation) => this.appliquerUne(operation) ?? operation);
  }

  /** Les feuilles telles que Grolot les rend à la réouverture. */
  enregistrees(): Feuille[] {
    return this.feuilles.map(({ id, nom, lignes, colonnes, cases }, position) => ({
      ...feuilleNeuve(nom, id, position),
      lignes: lignes.map((ligne, p) => ({ id: ligne, p, ps: null, h: null, m: false })),
      colonnes: colonnes.map((colonne, p) => ({ id: colonne, p, ps: null, w: null, m: false })),
      cellules: [...cases].map(([cle, contenu]) => {
        const [l, c] = cle.split('|');
        return { l, c, ...contenu };
      }),
    }));
  }

  photo(): Photo[] {
    return this.feuilles.map(({ nom, lignes, colonnes, cases }) => {
      const vues: Record<string, string> = {};
      for (const [cle, contenu] of cases) {
        const [l, c] = cle.split('|');
        const montree = montrer(contenu);
        if (montree) vues[adresse(lignes.indexOf(l), colonnes.indexOf(c))] = montree;
      }
      return { nom, cases: vues };
    });
  }

  private appliquerUne({ op, ...operation }: Operation): Operation | void {
    if (op === 'feuille.creer') {
      const { id, nom, position = this.feuilles.length } = operation;
      this.feuilles.splice(position, 0, { id, nom, lignes: [], colonnes: [], cases: new Map() });
      return;
    }
    // Tailles et masquage : sans effet sur les cases.
    if (op === 'ligne.modifier' || op === 'colonne.modifier') return;
    const feuille = this.feuilles.find(({ id }) => id === operation.feuille);
    if (!feuille) throw new Error(`${op} : feuille ${operation.feuille} inconnue de la base`);
    if (op === 'feuille.supprimer') this.feuilles = this.feuilles.filter((autre) => autre !== feuille);
    else if (op === 'feuille.modifier') this.modifier(feuille, operation);
    else if (op === 'cellules.ecrire') {
      // Comme l'API (`_saisies`) : les formules que l'éditeur de ce poste a récrites sans que personne y touche.
      const suivies = operation.cellules.flatMap(({ l, c, f, r }: any) => (f && r === 'contenu' ? [[l, c]] : []));
      return {
        op,
        ...operation,
        cellules: ecrire(feuille, operation.cellules),
        ...(suivies.length ? { suivies } : {}),
      };
    } else if (op === 'cellules.resultats')
      for (const { l, c, ...recue } of operation.cellules) {
        const cle = `${l}|${c}`;
        feuille.cases.set(cle, calculee(feuille.cases.get(cle) ?? VIDE, recue));
      }
    else {
      const [axe, geste] = op.split('.') as ['lignes' | 'colonnes', 'inserer' | 'supprimer'];
      if (geste === 'inserer') feuille[axe].splice(operation.position, 0, ...operation.ids);
      else retirer(feuille, axe, new Set(operation.ids));
    }
  }

  private modifier(feuille: FeuilleDeBase, { nom, position }: Record<string, any>): void {
    if (nom) feuille.nom = nom;
    if (position === undefined) return;
    this.feuilles = this.feuilles.filter((autre) => autre !== feuille);
    this.feuilles.splice(position, 0, feuille);
  }
}

const sansEtendue = ({ mat: _, ...style }: Case['s'] = {}): Case['s'] => style;

/**
 * Comme l'API (`style_ecrit`) : l'étendue suit la formule qu'elle décrit, et une case `remplie` par une autre n'en a plus ;
 * rien quand la case garde sa mise en forme.
 */
const styleEcrit = (avant: Case, { f, s, m }: any, remplie: boolean): Case['s'] | undefined => {
  const style = m ? { ...(s ?? avant.s), mat: m } : s;
  if (style) return f ? style : sansEtendue(style);
  return avant.s.mat && (remplie || f !== avant.f) ? sansEtendue(avant.s) : undefined;
};

/** Cases que la même formule, écrite avec elles, remplit depuis une autre. */
function remplieDepuisUneAutre({ lignes, colonnes }: FeuilleDeBase, cellules: any[]): (cellule: any) => boolean {
  const etendue = ({ s, m }: any): string | undefined => m ?? s?.mat;
  const place = ({ l, c }: any) => [lignes.indexOf(l), colonnes.indexOf(c)];
  const tetes = cellules.filter((cellule) => cellule.f && etendue(cellule));
  return (cellule) => {
    const [ligne, colonne] = place(cellule);
    return tetes.some((tete) => {
      if (etendue(cellule) || tete.f !== cellule.f) return false;
      const [hauteur, largeur] = etendue(tete)!.replace('d', '').split('x').map(Number);
      const [bas, droite] = [ligne - place(tete)[0], colonne - place(tete)[1]];
      return bas >= 0 && bas < hauteur && droite >= 0 && droite < largeur;
    });
  };
}

/** Comme l'API (`_cellules_ecrire`) : une formule remplacée vide ses autres cases, que les autres postes reçoivent aussi. */
function ecrire(feuille: FeuilleDeBase, cellules: any[]): object[] {
  const ecrites = new Set(cellules.map(({ l, c }) => `${l}|${c}`));
  const videes: object[] = [];
  const remplie = remplieDepuisUneAutre(feuille, cellules);
  const acceptees = cellules.map(({ r: _, m, ...recue }) => {
    const cle = `${recue.l}|${recue.c}`;
    const avant = feuille.cases.get(cle) ?? VIDE;
    const style = styleEcrit(avant, { ...recue, m }, remplie({ ...recue, m }));
    const { t = avant.t, v = '', f, n = avant.n, h = avant.h } = recue;
    feuille.cases.set(cle, { t, v, f: f || undefined, s: style ?? avant.s, n, h });
    if (avant.s.mat && (f !== avant.f || remplie({ ...recue, m })))
      for (const autre of remplies(feuille, cle, avant))
        if (!ecrites.has(autre)) {
          feuille.cases.set(autre, { ...feuille.cases.get(autre)!, t: 's', v: '', f: undefined });
          const [l, c] = autre.split('|');
          videes.push({ l, c, t: 's', v: '' });
        }
    return { ...recue, ...(style ? { s: style } : {}) };
  });
  return [...acceptees, ...videes];
}

/** Cases, hors la première, où cette formule est enregistrée. */
function remplies({ lignes, colonnes, cases }: FeuilleDeBase, tete: string, { f, s }: Case): string[] {
  const [l, c] = tete.split('|');
  const [hauteur, largeur] = String(s.mat).replace('d', '').split('x').map(Number);
  const [ligne, colonne] = [lignes.indexOf(l), colonnes.indexOf(c)];
  return lignes.slice(ligne, ligne + hauteur).flatMap((autreLigne) =>
    colonnes.slice(colonne, colonne + largeur).flatMap((autreColonne) => {
      const autre = cases.get(`${autreLigne}|${autreColonne}`);
      return autre?.f === f && !autre?.s.mat ? [`${autreLigne}|${autreColonne}`] : [];
    }),
  );
}

/** Comme l'API (`resultats.enregistrer`) : une valeur saisie reste, une formule arrive avec son étendue. */
const calculee = (avant: Case, { t, v, f, m }: any): Case => {
  if (!avant.f && (avant.v || !f)) return avant;
  const resultat = { ...avant, t: t ?? avant.t, v: v ?? '' };
  if (f === undefined) return resultat;
  return { ...resultat, f: f || undefined, s: { ...sansEtendue(avant.s), ...(f && m ? { mat: m } : {}) } };
};

function retirer(feuille: FeuilleDeBase, axe: 'lignes' | 'colonnes', ids: Set<string>): void {
  feuille[axe] = feuille[axe].filter((id) => !ids.has(id));
  for (const cle of feuille.cases.keys()) if (cle.split('|').some((id) => ids.has(id))) feuille.cases.delete(cle);
}

/** Différences entre deux états, « feuille!case : l'un / l'autre ». */
export function ecarts(un: Photo[], autre: Photo[]): string[] {
  const noms = (photos: Photo[]) => photos.map(({ nom }) => nom).join();
  if (noms(un) !== noms(autre)) return [`feuilles : ${noms(un)} / ${noms(autre)}`];
  return un.flatMap(({ nom, cases }, rang) => {
    const autres = autre[rang].cases;
    return [...new Set([...Object.keys(cases), ...Object.keys(autres)])].flatMap((place) => {
      const [a, b] = [cases[place] ?? 'vide', autres[place] ?? 'vide'];
      // Une formule qui se lit elle-même : l'éditeur rend 0 ou #NUM! selon la case d'où part son calcul.
      const boucle = a.includes('#NUM!') || b.includes('#NUM!');
      return a === b || boucle ? [] : [`${nom}!${place} : ${a} / ${b}`];
    });
  });
}

const plageDe = (texte: string) => {
  const [debut, fin = debut] = texte.split(':');
  const place = (nom: string) => [Number(nom.slice(1)) - 1, nom.charCodeAt(0) - 65];
  const [[l1, c1], [l2, c2]] = [place(debut), place(fin)];
  return { l1, c1, l2, c2 };
};

/** Commande de l'éditeur, comme le bouton ou le menu qui la porte. */
const commande = ({ frame }: Poste, corps: string) =>
  frame.evaluate((code) => {
    const { Asc } = window as any;
    return new Function('Asc', 'api', code)(Asc, Asc.editor);
  }, corps);

/** Une formule anglaise des scènes, telle que l'écrit un utilisateur : noms de sa langue, « ; » et virgule décimale. */
const dansSaLangue = ({ frame }: Poste, texte: string): Promise<string> =>
  texte.startsWith('=')
    ? frame.evaluate((formule) => {
        const { Asc, AscCommon, AscCommonExcel } = window as any;
        const { parserFormula: Formule, ParseResult, cFormulaFunctionToLocale } = AscCommonExcel;
        const culture = AscCommon.g_oDefaultCultureInfo;
        const decimal = culture.NumberDecimalSeparator;
        const lue = new Formule(formule.slice(1), null, Asc.editor.wbModel.getActiveWs());
        culture.NumberDecimalSeparator = '.';
        try {
          if (!lue.parse(false, false, new ParseResult())) return formule;
        } finally {
          culture.NumberDecimalSeparator = decimal;
        }
        return `=${lue.assembleLocale(cFormulaFunctionToLocale, true)}`;
      }, texte)
    : Promise.resolve(texte);

const surLaPlage = (corps: string) => async (poste: Poste, plage: string) => {
  await poste.choisir(plage);
  await commande(poste, corps);
};
const auClavier =
  (touches: string, attente = 0) =>
  async (poste: Poste, plage: string) => {
    await poste.choisir(plage);
    await poste.page.keyboard.press(touches);
    if (attente) await poste.page.waitForTimeout(attente);
  };

const GESTES = {
  tape: async (poste: Poste, plage: string, texte: string) => {
    await poste.choisir(plage);
    await poste.page.keyboard.type(await dansSaLangue(poste, texte));
    await poste.page.keyboard.press('Enter');
  },
  'tape en matrice': async (poste: Poste, plage: string, texte: string) => {
    await poste.choisir(plage);
    await poste.page.keyboard.type(await dansSaLangue(poste, texte));
    await poste.page.keyboard.press('ControlOrMeta+Shift+Enter');
  },
  efface: auClavier('Delete'),
  gras: auClavier('ControlOrMeta+b'),
  'met au format Texte': surLaPlage("api.asc_setCellFormat('@')"),
  copie: auClavier('ControlOrMeta+c', 150),
  coupe: auClavier('ControlOrMeta+x', 150),
  colle: auClavier('ControlOrMeta+v', 300),
  recopie: auClavier('ControlOrMeta+d'),
  'glisse une copie': async (poste: Poste, plage: string, vers: string) => {
    await poste.choisir(plage);
    const [depart, arrivee] = [plageDe(plage), plageDe(vers)];
    await commande(
      poste,
      `const vue = api.wb.getWorksheet();
       const plage = (l1, c1, l2, c2) => new Asc.Range(c1, l1, c2, l2);
       vue.moveRangeHandle(
         plage(${depart.l1}, ${depart.c1}, ${depart.l2}, ${depart.c2}),
         plage(${arrivee.l1}, ${arrivee.c1}, ${arrivee.l2}, ${arrivee.c2}),
         true)`,
    );
  },
  'recopie à droite': auClavier('ControlOrMeta+r'),
  trie: async (poste: Poste, plage: string) => {
    await poste.choisir(plage);
    await poste.frame.locator('.btn-sort-up:visible').first().click();
    await poste.page.waitForTimeout(300);
    await poste.reprendreLaMain();
  },
  fusionne: surLaPlage('api.asc_mergeCells(Asc.c_oAscMergeOptions.Merge)'),
  note: async (poste: Poste, plage: string, texte: string) => {
    await poste.choisir(plage);
    await commande(
      poste,
      `const note = new Asc.asc_CCommentData(null);
       note.asc_putText(${JSON.stringify(texte)});
       note.asc_putTime(String(Date.now()));
       note.asc_putUserName('Moi');
       note.asc_putDocumentFlag(false);
       api.asc_addComment(note)`,
    );
  },
  'ajoute une ligne': surLaPlage('api.asc_insertCells(Asc.c_oAscInsertOptions.InsertRows)'),
  'retire la ligne': surLaPlage('api.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteRows)'),
  'ajoute une colonne': surLaPlage('api.asc_insertCells(Asc.c_oAscInsertOptions.InsertColumns)'),
  'retire la colonne': surLaPlage('api.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteColumns)'),
  'pousse vers le bas': surLaPlage('api.asc_insertCells(Asc.c_oAscInsertOptions.InsertCellsAndShiftDown)'),
  'remonte les cases': surLaPlage('api.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteCellsAndShiftTop)'),
  ouvre: (poste: Poste, rang: string) => commande(poste, `api.asc_showWorksheet(${Number(rang)})`),
  renomme: (poste: Poste, nom: string) => commande(poste, `api.asc_renameWorksheet(${JSON.stringify(nom)})`),
  'retire la feuille': (poste: Poste) => commande(poste, 'api.asc_deleteWorksheet([api.wbModel.getActive()])'),
  annule: ({ page }: Poste) => page.keyboard.press('ControlOrMeta+z'),
  rétablit: ({ page }: Poste) => page.keyboard.press('ControlOrMeta+Shift+z'),
} satisfies Record<string, (poste: Poste, ...details: string[]) => Promise<unknown>>;
export type Geste = keyof typeof GESTES;
export type Pas = [geste: Geste, ...details: string[]];

/** Un éditeur ouvert sur le classeur. */
export class Poste {
  private constructor(
    readonly page: Page,
    readonly frame: Frame,
    private readonly l0: L0Collector,
  ) {}

  static async ouvrir(browser: Browser, baseURL: string | undefined): Promise<Poste> {
    const contexte = await browser.newContext({
      baseURL,
      // La langue des utilisateurs : une formule relue comme une saisie n'y a ni les mêmes noms ni les mêmes séparateurs.
      locale: 'fr-FR',
      viewport: { width: 1280, height: 900 },
      permissions: ['clipboard-read', 'clipboard-write'],
    });
    const page = await contexte.newPage();
    const l0 = new L0Collector(page);
    await l0.attach();
    // Cadre isolé où l'éditeur lit ce qu'il colle.
    l0.allowConsole(/Blocked script execution/);
    return new Poste(page, await ouvrir(page, FICHIER_VIDE), l0);
  }

  /**
   * L'app ouvre un fichier neuf avant de lier : la saisie laissée ouverte par la partie d'avant est abandonnée. Rend ce que
   * l'écran envoie alors.
   */
  async lier(feuilles: Feuille[]): Promise<Operation[]> {
    await this.frame.evaluate(() => (window as any).Asc.editor.asc_closeCellEditor(true));
    const { type } = await lierA(this.page, feuilles);
    if (type !== 'sheet:bound') throw new Error(`classeur non lié : ${type}`);
    const envoyees = await this.partis();
    await this.frame.evaluate(() => {
      const w = window as any;
      w.Asc.editor.asc_showWorksheet(0);
      w.AscCommon.History.Clear();
    });
    await this.reprendreLaMain();
    return envoyees;
  }

  async faire(geste: Geste, ...details: string[]): Promise<void> {
    await (GESTES[geste] as (poste: Poste, ...textes: string[]) => Promise<unknown>)(this, ...details);
  }

  async choisir(plage: string): Promise<void> {
    const { l1, c1, l2, c2 } = plageDe(plage);
    await this.frame.evaluate(
      ([ligne, colonne, derniere, fin]) => {
        const { Asc } = window as any;
        Asc.editor.wb.getWorksheet().setSelection(new Asc.Range(colonne, ligne, fin, derniere));
      },
      [l1, c1, l2, c2],
    );
  }

  /** Rend le clavier à la grille, sur une case hors du classeur. */
  async reprendreLaMain(): Promise<void> {
    const { x, y } = await point(this.page, this.frame, 12, 6);
    await this.page.mouse.click(x, y);
  }

  /** Confirme les questions ouvertes, et attend la fin du geste. */
  async finirLeGeste(): Promise<void> {
    await this.page.waitForTimeout(40);
    for (let essai = 0; essai < 4 && (await this.questionOuverte()); essai += 1) {
      const oui = this.frame.locator('.asc-window button', { hasText: /^\s*(OK|Yes|Oui|Delete)\s*$/ });
      const visible = oui.locator('visible=true');
      if (await visible.count()) await visible.last().click();
      else await this.page.keyboard.press('Escape');
      await this.page.waitForTimeout(150);
    }
    await this.frame.waitForFunction(() => {
      const { editor } = (window as any).Asc;
      return !editor.isLongAction() && !editor.isCellEdited;
    });
  }

  /** Ce que l'écran a envoyé depuis le dernier relevé, une fois ses questions confirmées. */
  async partis(): Promise<Operation[]> {
    await this.finirLeGeste();
    const operations = await envoyees(this.page);
    await viderRecus(this.page);
    return operations;
  }

  async recevoir(operations: Operation[], origine: 'ailleurs' | 'remise' = 'ailleurs'): Promise<Operation[]> {
    const { type, payload } = await reponse(this.page, 'sheet:apply', { operations, origine });
    if (type !== 'sheet:applied') throw new Error(`écriture refusée : ${type} ${JSON.stringify(payload)}`);
    return this.partis();
  }

  async photo(): Promise<Photo[]> {
    const feuilles = await this.frame.evaluate(() =>
      (window as any).Asc.editor.wbModel.aWorksheets.map((ws: any) => {
        const cases: { place: [number, number]; f?: string; v: string; s: object; n?: string }[] = [];
        const etendue = (formule: any, l: number, c: number) => {
          const ref = formule?.getArrayFormulaRef();
          if (!ref || ref.r1 !== l || ref.c1 !== c) return undefined;
          return `${ref.r2 - l + 1}x${ref.c2 - c + 1}${(formule.getCm() ?? null) === null ? '' : 'd'}`;
        };
        const notes = new Map((ws.aComments ?? []).map((note: any) => [`${note.nRow}:${note.nCol}`, note.sText]));
        for (let l = 0; l < 40; l += 1)
          for (let c = 0; c < 18; c += 1)
            ws._getCellNoEmpty(l, c, (cell: any) => {
              if (!cell) return;
              const plage = ws.getCell3(l, c);
              cases.push({
                place: [l, c],
                f: cell.getFormulaParsed() ? plage.getFormula() : undefined,
                v: cell.getValueWithoutFormat(),
                s: { b: Boolean(plage.getFont().getBold()), mat: etendue(cell.getFormulaParsed(), l, c) },
                n: notes.get(`${l}:${c}`) as string | undefined,
              });
            });
        return { nom: ws.getName() as string, cases };
      }),
    );
    return feuilles.map(({ nom, cases }: any) => ({
      nom,
      cases: Object.fromEntries(
        cases.flatMap(({ place: [l, c], ...contenu }: any) => {
          const montree = montrer(contenu);
          return montree ? [[adresse(l, c), montree]] : [];
        }),
      ),
    }));
  }

  /** Gestes que l'éditeur propose encore de défaire, puis de refaire. */
  pile(): Promise<[annuler: boolean, retablir: boolean]> {
    return this.frame.evaluate(() => {
      const { History } = (window as any).AscCommon;
      return [History.Can_Undo(), History.Can_Redo()];
    });
  }

  /** L'éditeur prévient qu'une formule se lit elle-même : un geste tiré au sort peut en taper une. */
  permettreLesCirculaires(): void {
    this.l0.allowAscError(({ id }) => id === '-320');
  }

  async fermer(testInfo: TestInfo): Promise<void> {
    await this.l0.assertClean(testInfo);
    await this.page.context().close();
  }

  private questionOuverte(): Promise<boolean> {
    return this.frame.evaluate(() => Number(document.querySelector('.modals-mask')?.getAttribute('counter')) > 0);
  }
}

/** Le classeur, ses postes et sa base, tenus à jour geste après geste. */
export class Classeur {
  readonly base: Base;

  private constructor(
    readonly postes: Poste[],
    feuilles: Feuille[],
  ) {
    this.base = new Base(feuilles);
  }

  static async lier(postes: Poste[]): Promise<Classeur> {
    const feuilles = depart();
    for (const poste of postes) await poste.lier(feuilles);
    return new Classeur(postes, feuilles);
  }

  /** Un geste du poste `rang` : enregistré, reçu par les autres. Rend ce qui diffère alors entre la base et un écran. */
  jouer(rang: number, ...geste: Pas): Promise<string[]> {
    return this.jouerEnsemble(rang, [geste]);
  }

  /** Plusieurs gestes du poste `rang`, enregistrés un par un et reçus d'un coup, comme la page rend son journal. */
  async jouerEnsemble(rang: number, gestes: Pas[]): Promise<string[]> {
    const auteur = this.postes[rang];
    const [acceptees, vus]: [Operation[], string[]] = [[], []];
    for (const [geste, ...details] of gestes) {
      await auteur.faire(geste, ...details);
      acceptees.push(...this.base.appliquer(await auteur.partis()));
      vus.push(...(await this.differences(rang)));
    }
    return [...vus, ...(await this.diffuser(acceptees, rang))];
  }

  /** Plusieurs gestes du poste `rang` à la suite, sans attendre : l'écran les envoie ensemble, comme ils ont été faits. */
  async jouerDunTrait(rang: number, gestes: Pas[]): Promise<string[]> {
    const auteur = this.postes[rang];
    for (const [geste, ...details] of gestes) {
      await auteur.faire(geste, ...details);
      await auteur.finirLeGeste();
    }
    const acceptees = this.base.appliquer(await auteur.partis());
    return [...(await this.differences(rang)), ...(await this.diffuser(acceptees, rang))];
  }

  /** Écriture venue d'ailleurs que des postes ouverts. */
  async recevoir(operations: Operation[]): Promise<string[]> {
    return this.diffuser(this.base.appliquer(operations));
  }

  /** Le classeur enregistré, rouvert sur le poste `rang` : le même, et rien n'en repart qu'un résultat. */
  async rouvrir(rang: number): Promise<string[]> {
    const parties = await this.postes[rang].lier(this.base.enregistrees());
    const saisies = parties.filter(({ op }) => op !== 'cellules.resultats');
    const renvoi = saisies.length ? [`rouvert, le poste ${rang + 1} envoie ${JSON.stringify(saisies)}`] : [];
    return [...renvoi, ...(await this.differences(rang))];
  }

  private async diffuser(operations: Operation[], sauf?: number): Promise<string[]> {
    // Chacun calcule ses résultats.
    const ecritures = operations.filter(({ op }) => op !== 'cellules.resultats');
    if (!ecritures.length) return [];
    const vus: string[] = [];
    for (const [rang, poste] of this.postes.entries()) {
      if (rang === sauf) continue;
      const renvoyees = await poste.recevoir(ecritures);
      const saisies = renvoyees.filter(({ op }) => op !== 'cellules.resultats');
      if (saisies.length) vus.push(`le poste ${rang + 1} renvoie ${JSON.stringify(saisies)}`);
      this.base.appliquer(renvoyees.filter((operation) => !saisies.includes(operation)));
      vus.push(...(await this.differences(rang)));
    }
    return vus;
  }

  private async differences(rang: number): Promise<string[]> {
    const vus = ecarts(this.base.photo(), await this.postes[rang].photo());
    return vus.map((ecart) => `base et poste ${rang + 1}, ${ecart}`);
  }
}
