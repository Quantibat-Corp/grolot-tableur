import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';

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
  writeFileSync(
    join(dist, 'sdkjs/common/AllFonts.js'),
    "window.__fonts_files = ['001', '002'];\nwindow.__fonts_infos = [['Liberation Sans', 0, -1, -1, -1, -1, -1, -1, -1], ['AR PL UMing', 1, -1, -1, -1, -1, -1, -1, -1]];",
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
    expect(manifeste.policesRetirees).toEqual(['002']);
  });

  it('refuses a dist without one of the kept editors', () => {
    const { dist, cible } = distFactice(EDITEURS.filter((editeur) => editeur !== 'sdkjs/word'));
    const resultat = construire(dist, cible);
    expect(resultat.status).toBe(1);
    expect(resultat.stderr).toContain('sdkjs/word');
    expect(existsSync(cible)).toBe(false);
  });
});
