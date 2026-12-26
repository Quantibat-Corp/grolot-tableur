// Classeurs du banc : fabrication des fichiers de départ (données synthétiques) et lecture du fichier enregistré
// par Grolot, pour comparer cellules, formules, formats et dimensions.
import { createZip, readZipEntries, readZipEntry } from 'ranuts/utils';

export type Valeur = string | number | { v?: string | number; f?: string; fmt?: string } | null;
export type FeuilleSource = {
  nom: string;
  lignes: Valeur[][];
  /** Largeurs en caractères, par lettre de colonne. */
  largeurs?: Record<string, number>;
  /** Hauteurs en points, par numéro de ligne. */
  hauteurs?: Record<number, number>;
  fusions?: string[];
  figer?: { lignes: number; colonnes: number };
  masquees?: { colonnes?: string[]; lignes?: number[] };
};

export const lettre = (index: number): string => {
  let n = index + 1;
  let s = '';
  while (n > 0) {
    const reste = (n - 1) % 26;
    s = String.fromCharCode(65 + reste) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
};

export const indexColonne = (lettres: string): number =>
  [...lettres].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;

export const position = (ref: string): { ligne: number; colonne: number } => {
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  if (!m) throw new Error(`Adresse invalide : ${ref}`);
  return { ligne: Number(m[2]) - 1, colonne: indexColonne(m[1]) };
};

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const echapper = (v: string) =>
  v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Classeur xlsx minimal mais complet : styles, formats de nombre, largeurs, hauteurs, fusions, volets, masquage. */
export function fabriquerClasseur(feuilles: FeuilleSource[]): Uint8Array {
  const formats: string[] = [];
  const style = (fmt?: string) => {
    if (!fmt) return 0;
    let i = formats.indexOf(fmt);
    if (i < 0) i = formats.push(fmt) - 1;
    return i + 1;
  };
  const parties = feuilles.map((feuille) => {
    const lignes = feuille.lignes
      .map((ligne, r) => {
        const cellules = ligne
          .map((brute, c) => {
            if (brute === null || brute === undefined) return '';
            const ref = `${lettre(c)}${r + 1}`;
            const cellule = typeof brute === 'object' ? brute : { v: brute };
            const s = style(cellule.fmt);
            const attr = `r="${ref}"${s ? ` s="${s}"` : ''}`;
            if (cellule.f) return `<c ${attr}><f>${echapper(cellule.f)}</f></c>`;
            if (typeof cellule.v === 'number') return `<c ${attr}><v>${cellule.v}</v></c>`;
            if (cellule.v === undefined) return `<c ${attr}/>`;
            return `<c ${attr} t="inlineStr"><is><t xml:space="preserve">${echapper(cellule.v)}</t></is></c>`;
          })
          .join('');
        const ht = feuille.hauteurs?.[r + 1];
        const cache = feuille.masquees?.lignes?.includes(r + 1);
        return `<row r="${r + 1}"${ht ? ` ht="${ht}" customHeight="1"` : ''}${cache ? ' hidden="1"' : ''}>${cellules}</row>`;
      })
      .join('');
    const colonnes = new Set([...Object.keys(feuille.largeurs ?? {}), ...(feuille.masquees?.colonnes ?? [])]);
    const cols = [...colonnes]
      .sort((a, b) => indexColonne(a) - indexColonne(b))
      .map((l) => {
        const i = indexColonne(l) + 1;
        const largeur = feuille.largeurs?.[l] ?? 9.140625;
        const cache = feuille.masquees?.colonnes?.includes(l);
        return `<col min="${i}" max="${i}" width="${largeur}" customWidth="1"${cache ? ' hidden="1"' : ''}/>`;
      })
      .join('');
    let volet = '';
    if (feuille.figer) {
      const { lignes: fl, colonnes: fc } = feuille.figer;
      const coin = `${lettre(fc)}${fl + 1}`;
      volet = `<pane${fc ? ` xSplit="${fc}"` : ''}${fl ? ` ySplit="${fl}"` : ''} topLeftCell="${coin}" activePane="bottomRight" state="frozen"/>`;
    }
    return (
      `${XML}<worksheet xmlns="${NS}" xmlns:r="${REL}">` +
      `<sheetViews><sheetView workbookViewId="0">${volet}</sheetView></sheetViews>` +
      '<sheetFormatPr defaultRowHeight="15"/>' +
      (cols ? `<cols>${cols}</cols>` : '') +
      `<sheetData>${lignes}</sheetData>` +
      (feuille.fusions?.length
        ? `<mergeCells count="${feuille.fusions.length}">${feuille.fusions.map((f) => `<mergeCell ref="${f}"/>`).join('')}</mergeCells>`
        : '') +
      '</worksheet>'
    );
  });
  const styles =
    `${XML}<styleSheet xmlns="${NS}">` +
    (formats.length
      ? `<numFmts count="${formats.length}">${formats.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${echapper(f)}"/>`).join('')}</numFmts>`
      : '') +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${formats.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
    formats
      .map((_, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`)
      .join('') +
    '</cellXfs></styleSheet>';
  return createZip([
    {
      name: '[Content_Types].xml',
      data:
        `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        parties
          .map(
            (_, i) =>
              `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
          )
          .join('') +
        '</Types>',
    },
    {
      name: '_rels/.rels',
      data: `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    },
    {
      name: 'xl/workbook.xml',
      data:
        `${XML}<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets>` +
        feuilles.map((f, i) => `<sheet name="${echapper(f.nom)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
        '</sheets></workbook>',
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data:
        `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        parties
          .map(
            (_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
          )
          .join('') +
        `<Relationship Id="rId${parties.length + 1}" Type="${REL}/styles" Target="styles.xml"/>` +
        '</Relationships>',
    },
    { name: 'xl/styles.xml', data: styles },
    ...parties.map((data, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data })),
  ]);
}

// ---------------------------------------------------------------- lecture

export type Cellule = { valeur: string | number | boolean | null; formule: string | null; format: string };
export type Feuille = {
  nom: string;
  cellules: Map<string, Cellule>;
  /** Largeur et masquage par lettre de colonne (colonnes décrites dans <cols>). */
  colonnes: Map<string, { largeur: number | null; masquee: boolean }>;
  lignes: Map<number, { hauteur: number | null; masquee: boolean }>;
  fusions: string[];
  figees: { lignes: number; colonnes: number } | null;
  filtre: string | null;
};
export type Classeur = { application: string | null; feuilles: Feuille[]; feuille: (nom?: string) => Feuille };

const FORMATS_INTEGRES: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  14: 'mm-dd-yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  49: '@',
};

const decoder = (t: string) =>
  t.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e: string) =>
    e[0] === '#'
      ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10))
      : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[e],
  );
const attribut = (balise: string, nom: string) => {
  const m = new RegExp(`\\s${nom}="([^"]*)"`).exec(balise);
  return m ? decoder(m[1]) : null;
};
const textes = (xml: string) => [...xml.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((m) => decoder(m[1])).join('');

async function partie(octets: Uint8Array, nom: string): Promise<string | null> {
  const data = await readZipEntry(octets, nom);
  return data ? new TextDecoder().decode(data) : null;
}

export async function lireClasseur(octets: Uint8Array): Promise<Classeur> {
  const noms = readZipEntries(octets).map((e) => e.name);
  const app = await partie(octets, 'docProps/app.xml');
  const application = app ? (/<Application>([^<]*)<\/Application>/.exec(app)?.[1] ?? null) : null;
  const workbook = (await partie(octets, 'xl/workbook.xml')) ?? '';
  const rels = (await partie(octets, 'xl/_rels/workbook.xml.rels')) ?? '';
  const cibles = new Map(
    [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => [attribut(m[0], 'Id'), attribut(m[0], 'Target')]),
  );
  const partages = [...((await partie(octets, 'xl/sharedStrings.xml')) ?? '').matchAll(/<si>([\s\S]*?)<\/si>/g)].map(
    (m) => textes(m[1]),
  );
  const stylesXml = (await partie(octets, 'xl/styles.xml')) ?? '';
  const formats = new Map<number, string>(
    [...stylesXml.matchAll(/<numFmt\b[^>]*\/?>/g)].map((m) => [
      Number(attribut(m[0], 'numFmtId')),
      attribut(m[0], 'formatCode') ?? '',
    ]),
  );
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)?.[1] ?? '';
  const formatDuStyle = [...xfs.matchAll(/<xf\b[^>]*>/g)].map((m) => {
    const id = Number(attribut(m[0], 'numFmtId') ?? 0);
    return formats.get(id) ?? FORMATS_INTEGRES[id] ?? `#${id}`;
  });

  const feuilles: Feuille[] = [];
  for (const m of workbook.matchAll(/<sheet\b[^>]*>/g)) {
    const nom = attribut(m[0], 'name') ?? '';
    const cible = (cibles.get(attribut(m[0], 'r:id')) ?? '').replace(/^\/?xl\//, '').replace(/^\//, '');
    const chemin = noms.includes(`xl/${cible}`) ? `xl/${cible}` : cible;
    const xml = (await partie(octets, chemin)) ?? '';
    const cellules = new Map<string, Cellule>();
    // Formules partagées : la cellule maîtresse porte le texte, les autres seulement son numéro (si).
    const maitresses = new Map<string, { formule: string; ref: string }>();
    for (const c of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const balise = `<c ${c[1]}>`;
      const ref = attribut(balise, 'r');
      if (!ref) continue;
      const type = attribut(balise, 't');
      const corps = c[2] ?? '';
      const v = /<v\b[^>]*>([^<]*)<\/v>/.exec(corps)?.[1];
      const baliseF = /<f\b[^>]*\/?>/.exec(corps)?.[0];
      let f = /<f\b[^>]*>([^<]*)<\/f>/.exec(corps)?.[1];
      if (baliseF && attribut(baliseF, 't') === 'shared') {
        const si = attribut(baliseF, 'si') ?? '';
        if (f) maitresses.set(si, { formule: decoder(f), ref });
        else if (maitresses.has(si)) {
          const m = maitresses.get(si)!;
          f = decaler(
            m.formule,
            position(ref).ligne - position(m.ref).ligne,
            position(ref).colonne - position(m.ref).colonne,
          );
        }
      }
      let valeur: Cellule['valeur'] = null;
      if (type === 's' && v !== undefined) valeur = partages[Number(v)] ?? null;
      else if (type === 'inlineStr') valeur = textes(corps);
      else if (type === 'str') valeur = v !== undefined ? decoder(v) : null;
      else if (type === 'b') valeur = v === '1';
      else if (type === 'e') valeur = v ?? null;
      else if (v !== undefined) valeur = Number(v);
      cellules.set(ref, {
        valeur,
        formule: f !== undefined && f !== '' ? decoder(f) : null,
        format: formatDuStyle[Number(attribut(balise, 's') ?? 0)] ?? 'General',
      });
    }
    const colonnes = new Map<string, { largeur: number | null; masquee: boolean }>();
    for (const col of xml.matchAll(/<col\b[^>]*>/g)) {
      const min = Number(attribut(col[0], 'min'));
      const max = Math.min(Number(attribut(col[0], 'max')), min + 200);
      for (let i = min; i <= max; i++)
        colonnes.set(lettre(i - 1), {
          largeur: attribut(col[0], 'width') ? Number(attribut(col[0], 'width')) : null,
          masquee: attribut(col[0], 'hidden') === '1' || attribut(col[0], 'hidden') === 'true',
        });
    }
    const lignes = new Map<number, { hauteur: number | null; masquee: boolean }>();
    for (const row of xml.matchAll(/<row\b[^>]*>/g)) {
      lignes.set(Number(attribut(row[0], 'r')), {
        hauteur: attribut(row[0], 'ht') ? Number(attribut(row[0], 'ht')) : null,
        masquee: attribut(row[0], 'hidden') === '1' || attribut(row[0], 'hidden') === 'true',
      });
    }
    const pane = /<pane\b[^>]*>/.exec(xml)?.[0];
    const figees =
      pane && /state="frozen/.test(pane)
        ? { lignes: Number(attribut(pane, 'ySplit') ?? 0), colonnes: Number(attribut(pane, 'xSplit') ?? 0) }
        : null;
    feuilles.push({
      nom,
      cellules,
      colonnes,
      lignes,
      fusions: [...xml.matchAll(/<mergeCell\b[^>]*>/g)].map((x) => attribut(x[0], 'ref') ?? ''),
      figees,
      filtre: attribut(/<autoFilter\b[^>]*>/.exec(xml)?.[0] ?? '', 'ref'),
    });
  }
  return {
    application,
    feuilles,
    feuille: (nom) => {
      const f = nom ? feuilles.find((x) => x.nom === nom) : feuilles[0];
      if (!f) throw new Error(`Feuille ${nom} absente du fichier enregistré.`);
      return f;
    },
  };
}

/** Valeur lue d'une cellule du fichier, `null` si vide ou absente. */
export const valeurDe = (feuille: Feuille, ref: string) => feuille.cellules.get(ref)?.valeur ?? null;

/** Décale les références relatives d'une formule (A1, $A1, A$1), hors chaînes, comme une formule recopiée. */
export function decaler(formule: string, lignes: number, colonnes: number): string {
  return formule
    .split(/("(?:[^"]|"")*")/)
    .map((morceau, i) =>
      i % 2
        ? morceau
        : morceau.replace(
            /(^|[^A-Za-z0-9_.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g,
            (_t, avant, dc, col, dl, lig) => {
              const c = dc ? col : lettre(indexColonne(col) + colonnes);
              const l = dl ? lig : String(Number(lig) + lignes);
              return `${avant}${dc}${c}${dl}${l}`;
            },
          ),
    )
    .join('');
}
