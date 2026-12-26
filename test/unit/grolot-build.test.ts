import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { decode, encode } from '../../bin/lib/selection-bin.mjs';

const EDITEURS = [
  'sdkjs/cell',
  'sdkjs/word',
  'sdkjs/pdf',
  'sdkjs/slide',
  'sdkjs/visio',
  'web-apps/apps/spreadsheeteditor',
  'web-apps/apps/documenteditor',
  'web-apps/apps/pdfeditor',
  'web-apps/apps/presentationeditor',
  'web-apps/apps/visioeditor',
];

const dossiers: string[] = [];

function fiche(name: string) {
  return {
    name,
    altNames: [],
    path: `/fonts/${name}.ttf`,
    index: 0,
    italic: 0,
    bold: 0,
    fixed: 0,
    panose: Array(10).fill(0),
    unicodeRange: [0, 0, 0, 0],
    codePageRange: [0, 0],
    weight: 400,
    width: 5,
    familyClass: 0,
    format: 0,
    avgCharWidth: 0,
    ascent: 0,
    descent: 0,
    lineGap: 0,
    xHeight: 0,
    capHeight: 0,
    type: 0,
    trailing: Buffer.alloc(0),
  };
}

function selection(familles: string[]) {
  return encode({ records: familles.map(fiche) });
}

function catalogue(cible: string) {
  const window: Record<string, unknown> = {};
  new Function('window', readFileSync(join(cible, 'sdkjs/common/AllFonts.js'), 'utf8'))(window);
  return window as { __fonts_files: string[]; __fonts_infos: unknown[][]; g_fonts_selection_bin: string };
}

function distFactice(editeurs = EDITEURS) {
  const racine = mkdtempSync(join(tmpdir(), 'grolot-build-'));
  dossiers.push(racine);
  const dist = join(racine, 'dist');
  for (const editeur of editeurs) {
    mkdirSync(join(dist, editeur), { recursive: true });
    writeFileSync(join(dist, editeur, 'app.js'), '//');
  }
  mkdirSync(join(dist, 'sdkjs/common'), { recursive: true });
  mkdirSync(join(dist, 'fonts'), { recursive: true });
  writeFileSync(join(dist, 'editor.html'), '<!doctype html>');
  writeFileSync(join(dist, 'fonts/001'), 'latin');
  writeFileSync(join(dist, 'fonts/002'), 'cjk');
  writeFileSync(join(dist, 'fonts/003'), 'simsun');
  writeFileSync(join(dist, 'fonts/004'), 'nanum gothic');
  writeFileSync(join(dist, 'fonts/005'), 'noto sans kr');
  writeFileSync(join(dist, 'fonts/006'), 'nanum myeongjo');
  writeFileSync(
    join(dist, 'sdkjs/common/AllFonts.js'),
    [
      '\uFEFFwindow["__all_fonts_js_version__"] = 2;',
      "window.__fonts_files = ['001', '002', '003', '004', '005', '006'];",
      "window.__fonts_infos = [['Liberation Sans', 0, -1, -1, -1, -1, -1, -1, -1], ['AR PL UMing', 1, -1, -1, -1, -1, -1, -1, -1], ['SimSun', 2, -1, -1, -1, -1, -1, -1, -1], ['NanumGothic', 3, -1, -1, -1, -1, -1, -1, -1], ['Noto Sans KR', 4, -1, -1, -1, -1, -1, -1, -1], ['NanumMyeongjo', 5, -1, -1, -1, -1, -1, -1, -1]];",
      `window.g_fonts_selection_bin = "${selection(['Liberation Sans', 'AR PL UMing', 'SimSun', 'NanumGothic', 'Noto Sans KR', 'NanumMyeongjo'])}";`,
    ].join('\n'),
  );
  return { racine, dist, cible: join(racine, 'dist-grolot') };
}

function construire(dist: string, cible: string) {
  return spawnSync(process.execPath, ['bin/build-grolot.mjs', dist, cible], { encoding: 'utf8' });
}

afterEach(() => {
  for (const dossier of dossiers.splice(0)) rmSync(dossier, { recursive: true, force: true });
});

describe('bin/build-grolot.mjs', () => {
  it('keeps the spreadsheet, document and PDF editors and drops presentation and Visio', () => {
    const { dist, cible } = distFactice();
    const resultat = construire(dist, cible);
    expect(resultat.status, resultat.stderr).toBe(0);
    for (const garde of [
      'sdkjs/cell',
      'sdkjs/word',
      'sdkjs/pdf',
      'web-apps/apps/spreadsheeteditor',
      'web-apps/apps/documenteditor',
      'web-apps/apps/pdfeditor',
    ]) {
      expect(existsSync(join(cible, garde)), garde).toBe(true);
    }
    for (const retire of [
      'sdkjs/slide',
      'sdkjs/visio',
      'web-apps/apps/presentationeditor',
      'web-apps/apps/visioeditor',
    ]) {
      expect(existsSync(join(cible, retire)), retire).toBe(false);
    }
    expect(existsSync(join(cible, 'fonts/001'))).toBe(true);
    expect(existsSync(join(cible, 'fonts/002'))).toBe(false);
    const manifeste = JSON.parse(readFileSync(join(cible, 'grolot-build.json'), 'utf8'));
    expect(manifeste.editeursGardes).toContain('web-apps/apps/documenteditor');
    expect(manifeste.policesRetirees).toEqual(['002', '005', '006']);
  });

  it('points the removed font files to the kept font of their script and drops their families from automatic selection', () => {
    const { dist, cible } = distFactice();
    const resultat = construire(dist, cible);
    expect(resultat.status, resultat.stderr).toBe(0);
    const apres = catalogue(cible);
    expect(apres.__fonts_files).toEqual(['001', '003', '003', '004', '004', '004']);
    expect(apres.__fonts_infos.map((ligne) => ligne[0])).toEqual([
      'Liberation Sans',
      'AR PL UMing',
      'SimSun',
      'NanumGothic',
      'Noto Sans KR',
      'NanumMyeongjo',
    ]);
    expect(decode(apres.g_fonts_selection_bin).records.map((r: { name: string }) => r.name)).toEqual([
      'Liberation Sans',
      'SimSun',
      'NanumGothic',
    ]);
    for (const fichier of new Set(apres.__fonts_files))
      expect(existsSync(join(cible, 'fonts', fichier)), fichier).toBe(true);
  });

  it('refuses a dist without one of the kept editors', () => {
    const { dist, cible } = distFactice(EDITEURS.filter((editeur) => editeur !== 'sdkjs/word'));
    const resultat = construire(dist, cible);
    expect(resultat.status).toBe(1);
    expect(resultat.stderr).toContain('sdkjs/word');
    expect(existsSync(cible)).toBe(false);
  });
});
