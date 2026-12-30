import { describe, expect, it, vi } from 'vitest';
import {
  CLASSEUR_NON_LIE,
  CLASSEUR_PROTEGE,
  FICHIER_ILLISIBLE,
  FORMAT_REFUSE,
  ImportFeuilles,
  LECTURE_SEULE,
  nomsLibres,
  renommerFeuilles,
  type ClasseurImport,
} from '../../lib/grolot/import-feuilles';

describe('noms des feuilles importées', () => {
  it('garde le nom du fichier s’il est libre, ajoute « (2) », « (3) »… sinon, sans tenir compte de la casse', () => {
    expect(nomsLibres(['Métré', 'Récap', 'Lot 2'], ['métré', 'Métré (2)', 'Chiffrage'])).toEqual([
      'Métré (3)',
      'Récap',
      'Lot 2',
    ]);
  });

  it('reste dans les 31 caractères, deux feuilles importées ne prennent pas le même nom', () => {
    const long = 'Métré des peintures intérieures RDC';
    const [nom] = nomsLibres([long], [long.slice(0, 31)]);
    expect(nom).toBe(`${long.slice(0, 27)} (2)`);
    expect(nom).toHaveLength(31);
    expect(nomsLibres(['A', 'A (2)'], ['A'])).toEqual(['A (2)', 'A (2) (2)']);
  });
});

describe('formules vers les feuilles renommées', () => {
  const renommages = new Map([
    ['métré', 'Métré (2)'],
    ['recap', 'Recap (2)'],
  ]);

  it('réécrit les références citées ou non, et les plages entre feuilles', () => {
    expect(renommerFeuilles("'Métré'!D5+Recap!A1*2", renommages)).toBe("'Métré (2)'!D5+'Recap (2)'!A1*2");
    expect(renommerFeuilles('SUM(Métré:Recap!B2:B4)', renommages)).toBe("SUM('Métré (2):Recap (2)'!B2:B4)");
    expect(renommerFeuilles('MÉTRÉ!A1', renommages)).toBe("'Métré (2)'!A1");
  });

  it('laisse les textes, les autres feuilles, les classeurs externes et les noms sans « ! »', () => {
    expect(renommerFeuilles('"Métré!D5"&Autre!A1&Métré', renommages)).toBe('"Métré!D5"&Autre!A1&Métré');
    expect(renommerFeuilles('"Il dit ""Métré!A1"""&[1]Métré!A1', renommages)).toBe('"Il dit ""Métré!A1"""&[1]Métré!A1');
    expect(renommerFeuilles("'L''atelier'!A1+Tableau1[[#Totaux],[Métré]]", renommages)).toBe(
      "'L''atelier'!A1+Tableau1[[#Totaux],[Métré]]",
    );
  });

  it('cite un nouveau nom qui porte une apostrophe', () => {
    expect(renommerFeuilles('Métré!A1', new Map([['métré', "L'atelier (2)"]]))).toBe("'L''atelier (2)'!A1");
  });
});

/** Feuille factice : nom et identifiant. */
class Feuille {
  constructor(
    public nom: string,
    public id: string,
  ) {}
  getName() {
    return this.nom;
  }
  setName(nom: string) {
    this.nom = nom;
  }
  getId() {
    return this.id;
  }
  getIndex() {
    return 0;
  }
  getRowsCount() {
    return 0;
  }
  getColsCount() {
    return 0;
  }
}

/** Éditeur factice : le convertisseur rend les noms des feuilles du fichier, le collage les ajoute au classeur. */
function editeur(options: { feuillesFichier?: string[]; conversion?: () => never; lectureSeule?: boolean } = {}) {
  const modele = { aWorksheets: [new Feuille('Métré', 'ws-metre')] as Feuille[], DrawingDocument: {}, theme: {} };
  const colle: { contenus: string[]; position: number; noms: string[] }[] = [];
  let suivant = 0;
  const win = {
    AscCommon: {
      x2t: {
        convertToBin: vi.fn(async () => {
          options.conversion?.();
          return { binary: options.feuillesFichier ?? ['Métré', 'Récap'] };
        }),
      },
    },
    AscFormat: { ExecuteNoHistory: (fn: () => void) => fn() },
    AscCommonExcel: {
      executeInR1C1Mode: (_r1c1: boolean, fn: () => void) => fn(),
      Workbook: class {
        aWorksheets: Feuille[] = [];
        dependencyFormulas = { defNames: { wb: {}, sheet: {} } };
        setCommonIndexObjectsFrom() {}
      },
      BinaryFileReader: class {
        Read(noms: string[], classeur: { aWorksheets: Feuille[] }) {
          classeur.aWorksheets = noms.map((nom, rang) => new Feuille(nom, `lu-${rang}`));
        }
      },
      g_clipboardExcel: { copyProcessor: { getBinaryForCopy: (ws: Feuille) => `xslData;${ws.getName()}` } },
    },
    Asc: {
      c_oAscDefNameType: { table: 1 },
      editor: {
        wbModel: modele,
        canEdit: () => !options.lectureSeule,
        asc_isProtectedWorkbook: () => false,
        wb: {
          pasteSheets(contenus: string[], position: number, noms: string[]) {
            colle.push({ contenus, position, noms });
            for (const nom of noms) modele.aWorksheets.push(new Feuille(nom, `ws-${++suivant}`));
          },
        },
      },
    },
  };
  const classeur: ClasseurImport & { [k: string]: any } = {
    estLie: vi.fn(() => true),
    vider: vi.fn(),
    idFeuille: vi.fn((wsId: string) => (wsId === 'ws-metre' ? 'metre' : `grolot-${wsId}`)),
    montrer: vi.fn(),
  };
  const importeur = new ImportFeuilles(
    classeur,
    () => win,
    () => false,
  );
  return { win, modele, colle, classeur, importeur };
}

const OCTETS = new Uint8Array([80, 75, 3, 4]);

describe('import de feuilles', () => {
  it('colle les feuilles du fichier après les autres, sous des noms libres, ouvre la première, rend leurs ids', async () => {
    const { importeur, colle, classeur, win } = editeur();
    const ids = await importeur.importer({ bytes: OCTETS, fileName: 'Métré entreprise.XLSX' });
    expect(win.AscCommon.x2t.convertToBin).toHaveBeenCalledWith(OCTETS, 'import', 'xlsx');
    expect(colle).toEqual([
      { contenus: ['xslData;Métré (2)', 'xslData;Récap'], position: 1, noms: ['Métré (2)', 'Récap'] },
    ]);
    expect(classeur.vider).toHaveBeenCalledTimes(2);
    expect(classeur.montrer).toHaveBeenCalledWith('ws-1');
    expect(ids).toEqual(['grolot-ws-1', 'grolot-ws-2']);
  });

  it('accepte un ArrayBuffer et le format ods', async () => {
    const { importeur, win } = editeur({ feuillesFichier: ['Relevé'] });
    await importeur.importer({ bytes: OCTETS.buffer, fileName: 'releve.ods' });
    expect(win.AscCommon.x2t.convertToBin).toHaveBeenCalledWith(OCTETS, 'import', 'ods');
  });

  it.each([
    ['format refusé', { bytes: OCTETS, fileName: 'metre.pdf' }, FORMAT_REFUSE],
    ['fichier vide', { bytes: new Uint8Array(), fileName: 'metre.xlsx' }, FICHIER_ILLISIBLE],
    ['sans octets', { fileName: 'metre.xlsx' }, FICHIER_ILLISIBLE],
  ])('%s : refusé', async (_cas, payload, message) => {
    const { importeur, colle } = editeur();
    await expect(importeur.importer(payload)).rejects.toThrow(message);
    expect(colle).toEqual([]);
  });

  it('fichier illisible pour le convertisseur ou sans feuille : rien n’est ajouté', async () => {
    const illisible = editeur({
      conversion: () => {
        throw new Error('Document conversion failed: code 88');
      },
    });
    await expect(illisible.importeur.importer({ bytes: OCTETS, fileName: 'm.xlsx' })).rejects.toThrow(
      FICHIER_ILLISIBLE,
    );
    expect(illisible.colle).toEqual([]);
    const vide = editeur({ feuillesFichier: [] });
    await expect(vide.importeur.importer({ bytes: OCTETS, fileName: 'm.xls' })).rejects.toThrow(FICHIER_ILLISIBLE);
    expect(vide.colle).toEqual([]);
  });

  it('lecture seule, classeur protégé ou non lié : refusé sans conversion', async () => {
    const seul = editeur({ lectureSeule: true });
    await expect(seul.importeur.importer({ bytes: OCTETS, fileName: 'm.xlsx' })).rejects.toThrow(LECTURE_SEULE);
    expect(seul.win.AscCommon.x2t.convertToBin).not.toHaveBeenCalled();

    const parHote = editeur();
    const refus = new ImportFeuilles(
      parHote.classeur,
      () => parHote.win,
      () => true,
    );
    await expect(refus.importer({ bytes: OCTETS, fileName: 'm.xlsx' })).rejects.toThrow(LECTURE_SEULE);

    const protege = editeur();
    (protege.win.Asc.editor as any).asc_isProtectedWorkbook = () => true;
    await expect(protege.importeur.importer({ bytes: OCTETS, fileName: 'm.xlsx' })).rejects.toThrow(CLASSEUR_PROTEGE);

    const delie = editeur();
    delie.classeur.estLie = vi.fn(() => false);
    await expect(delie.importeur.importer({ bytes: OCTETS, fileName: 'm.xlsx' })).rejects.toThrow(CLASSEUR_NON_LIE);
    for (const { colle } of [seul, parHote, protege, delie]) expect(colle).toEqual([]);
  });
});
