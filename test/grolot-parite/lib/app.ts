// L'app de bureau Grolot pilotée comme un utilisateur : vrais clics, vraies touches, dans le tableur embarqué.
//
// L'app est lancée depuis un dossier à soi (.artifacts/grolot-parite/app) qui reprend le build local de la webapp
// et sert le paquet du tableur essayé, avec un profil à soi : une autre fenêtre Grolot ouverte sur le poste n'est
// ni fermée ni touchée.
import { _electron as electron, expect, type ElectronApplication, type Frame, type Page } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, rmSync, symlinkSync } from 'node:fs';
import { join } from 'node:path';
import { env, identifiants } from './env';
import { lettre, position } from './xlsx';

const ATTENTE_EDITEUR = 120_000;
const ATTENTE_ENREGISTREMENT = 60_000;
/** Délai d'export de la webapp (SAVE_DELAY_MS) plus l'export lui-même : sans envoi pendant ce temps, tout est parti. */
const CALME = 4_000;

/** Dossier d'app : build de la webapp en liens, tableur essayé à la place de .artifacts/tableur/current. */
function dossierApp(): string {
  const webapp = env.webapp();
  if (!existsSync(join(webapp, 'dist/electron/main.cjs')))
    throw new Error(
      `${webapp}/dist/electron/main.cjs absent : construire l'app de bureau locale (docs/grolot/parite-tableur.md).`,
    );
  if (!existsSync(join(env.tableur(), 'editor.html')))
    throw new Error(`${env.tableur()}/editor.html absent : node bin/build-grolot.mjs.`);
  const app = join(env.travail(), 'app');
  rmSync(app, { recursive: true, force: true });
  mkdirSync(join(app, '.artifacts/tableur'), { recursive: true });
  copyFileSync(join(webapp, 'package.json'), join(app, 'package.json'));
  // Sous Windows, une jonction : un lien symbolique y exige des droits d'administrateur.
  const lier = (cible: string, lien: string) => symlinkSync(cible, lien, WINDOWS ? 'junction' : 'dir');
  for (const nom of ['dist', 'electron', 'node_modules']) lier(join(webapp, nom), join(app, nom));
  lier(env.tableur(), join(app, '.artifacts/tableur/current'));
  return app;
}

const WINDOWS = process.platform === 'win32';

/** Electron de la webapp : l'exécutable dépend du système. */
function electronDeLaWebapp(): string {
  const dist = join(env.webapp(), 'node_modules/electron/dist');
  return WINDOWS ? join(dist, 'electron.exe') : join(dist, 'Electron.app/Contents/MacOS/Electron');
}

/** Ferme une app du banc restée ouverte par un run interrompu (elle garde le verrou de son profil). */
function fermerAppRestee(dossier: string): void {
  try {
    if (WINDOWS) {
      const motif = dossier.replace(/'/g, "''");
      execFileSync('powershell.exe', [
        '-NoProfile',
        '-Command',
        `Get-CimInstance Win32_Process -Filter "Name='electron.exe'" | Where-Object { $_.CommandLine -like '*${motif}*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }`,
      ]);
    } else execFileSync('pkill', ['-f', dossier]);
  } catch {}
}

export class AppBureau {
  /** Éditeurs ouverts depuis la dernière fermeture : chacun doit confirmer son enregistrement avant de partir. */
  private ouverts: Editeur[] = [];

  private constructor(
    readonly app: ElectronApplication,
    readonly page: Page,
  ) {}

  static async lancer(): Promise<AppBureau> {
    // Une app du banc restée ouverte par un run interrompu garde le verrou de son profil : on la ferme. Seules
    // les apps lancées depuis le dossier du banc sont visées.
    fermerAppRestee(join(env.travail(), 'app'));
    const dossier = dossierApp();
    const profil = join(env.travail(), 'profil');
    mkdirSync(profil, { recursive: true });
    const app = await electron.launch({
      executablePath: electronDeLaWebapp(),
      args: [dossier],
      cwd: dossier,
      env: { ...process.env, GROLOT_DESKTOP_TEST_PROFILE: profil } as Record<string, string>,
      timeout: 90_000,
    });
    const page = await app.firstWindow();
    page.on('pageerror', (e) => console.log('erreur de page :', e.message.slice(0, 200)));
    await page.waitForLoadState('domcontentloaded');
    const bureau = new AppBureau(app, page);
    await bureau.seConnecter();
    return bureau;
  }

  private async seConnecter(): Promise<void> {
    const { page } = this;
    const limite = Date.now() + 60_000;
    // L'app choisit sa page après avoir relu la session du profil : attendre la connexion ou l'espace.
    while (Date.now() < limite && !/\/(authentification|espace|onboarding)/.test(page.url()))
      await page.waitForTimeout(250);
    if (page.url().includes('/authentification')) {
      const { email, password } = identifiants();
      await page.locator('input[type="email"], input[name="email"]').first().fill(email);
      await page.locator('input[type="password"]').first().fill(password);
      await page.locator('button[type="submit"]').first().click();
      await page.waitForURL((u) => !u.pathname.includes('/authentification'), { timeout: 60_000 });
    }
    await page
      .getByRole('button', { name: 'Refuser' })
      .click({ timeout: 3_000 })
      .catch(() => {});
  }

  /**
   * Entrée du menu Édition de l'app (undo, redo, cut, copy, paste, selectall), cliquée comme à la souris dans
   * l'app activée. Les touches envoyées par Playwright vont directement à la page, sans passer par ce menu.
   */
  async raccourciMenu(role: 'undo' | 'redo' | 'cut' | 'copy' | 'paste' | 'selectall'): Promise<void> {
    const trouve = await this.app.evaluate(({ app, Menu, BrowserWindow, webContents }, role) => {
      const chercher = (items: any[]): any => {
        for (const item of items) {
          // Par son rôle natif, ou par son libellé quand l'app tient l'entrée elle-même.
          if (String(item.role ?? '').toLowerCase() === role || item.label === libelles[role]) return item;
          const dedans = item.submenu ? chercher(item.submenu.items) : null;
          if (dedans) return dedans;
        }
        return null;
      };
      const libelles: Record<string, string> = {
        undo: 'Annuler',
        redo: 'Rétablir',
        cut: 'Couper',
        copy: 'Copier',
        paste: 'Coller',
        selectall: 'Tout sélectionner',
      };
      const item = chercher(Menu.getApplicationMenu()?.items ?? []);
      if (!item) return false;
      // On ne clique un menu que dans l'app active : l'app lancée par Playwright est activée comme par l'utilisateur.
      app.focus({ steal: true });
      const fenetre = BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0];
      fenetre?.focus();
      item.click(undefined, fenetre, webContents.getFocusedWebContents() ?? fenetre?.webContents);
      return true;
    }, role);
    if (!trouve) throw new Error(`Entrée ${role} absente du menu de l'app.`);
    await this.page.waitForTimeout(400);
  }

  get origine(): string {
    return new URL(this.page.url()).origin;
  }

  /** Ouvre une pièce de l'étude dans le tableur et attend que sa feuille soit chargée. */
  async ouvrirPiece(etude: string, key: string, titre: string): Promise<Editeur> {
    return this.ouvrir(`/espace/etudes/${etude}/administratif?piece=${key}`, titre, /\/document\/office\/$/);
  }

  /** Classeur Métré et Chiffrage de l'étude (onglet metre ou chiffrage). */
  async ouvrirClasseur(etude: string, module: 'metre' | 'chiffrage'): Promise<Editeur> {
    // L'étude du banc a une ligne de métré : après « Commencer » (onglet pas encore ouvert dans l'entreprise),
    // la page montre le classeur, chargé d'avance, comme pour l'utilisateur.
    return this.ouvrir(
      `/espace/etudes/${etude}/${module}`,
      'Classeur',
      /\/classeurs\/[^/]+\/operations\/$/,
      async () => {
        const commencer = this.page.getByRole('button', { name: 'Commencer', exact: true });
        if (await commencer.isVisible().catch(() => false)) await commencer.click().catch(() => {});
        if (
          await this.page
            .getByText('Le classeur n’a pas pu s’ouvrir')
            .isVisible()
            .catch(() => false)
        )
          throw new Error('Le classeur n’a pas pu s’ouvrir (message affiché par la page).');
      },
    );
  }

  /** Va à une adresse de l'app et attend le tableur dont le document porte ce titre ; `envois` : requêtes d'enregistrement. */
  async ouvrir(chemin: string, titre: string, envois: RegExp, chaqueTour?: () => Promise<void>): Promise<Editeur> {
    const adresse = `${this.origine}${chemin}`;
    await this.page.goto(adresse);
    const limite = Date.now() + ATTENTE_EDITEUR;
    while (Date.now() < limite) {
      if (this.page.url().includes('/authentification')) {
        await this.seConnecter();
        await this.page.goto(adresse);
      }
      await chaqueTour?.();
      for (const frame of this.page.frames()) {
        const pret = await frame
          .evaluate((t) => {
            const w = window as any;
            const titreDoc = String(w.Asc?.editor?.documentTitle ?? '');
            return Boolean(w.Asc?.editor?.wb?.getWorksheet?.()) && titreDoc.startsWith(t);
          }, titre)
          .catch(() => false);
        // Un éditeur chargé d'avance existe déjà, caché (cadre de taille nulle) : on attend celui qui est affiché.
        const boite = pret
          ? await (await frame.frameElement().catch(() => null))?.boundingBox().catch(() => null)
          : null;
        if (pret && boite && boite.width > 100 && boite.height > 100) {
          const editeur = new Editeur(this.page, frame, envois);
          this.ouverts.push(editeur);
          await editeur.pret();
          return editeur;
        }
      }
      await this.page.waitForTimeout(100);
    }
    const titres = await Promise.all(
      this.page
        .frames()
        .map((f) => f.evaluate(() => String((window as any).Asc?.editor?.documentTitle ?? '-')).catch(() => '?')),
    );
    await this.page.screenshot({ path: join(env.travail(), `echec-ouverture-${Date.now()}.png`) }).catch(() => {});
    throw new Error(
      `La pièce ${titre} ne s'est pas ouverte dans le tableur (${this.page.url()} ; cadres : ${titres.join(', ')}).`,
    );
  }

  /** Quitte l'éditeur par la navigation de l'app, seulement une fois chaque saisie confirmée enregistrée. */
  async quitter(etude: string): Promise<void> {
    const ouverts = this.ouverts;
    this.ouverts = [];
    for (const editeur of ouverts) {
      if (editeur.frame.isDetached()) continue;
      await editeur.touche('Escape').catch(() => {});
      await editeur.attendreCalme();
    }
    await this.page.goto(`${this.origine}/espace/etudes/${etude}/administratif`);
    await this.page.waitForTimeout(500);
  }

  async fermer(): Promise<void> {
    const processus = this.app.process();
    await Promise.race([this.app.close(), new Promise((fin) => setTimeout(fin, 15_000))]);
    if (processus.exitCode === null) processus.kill('SIGKILL');
  }
}

type Point = { x: number; y: number };
export type Selection = { r1: number; c1: number; r2: number; c2: number };

/** La feuille ouverte dans le tableur : géométrie des cellules, actions de l'utilisateur, lecture du modèle. */
export class Editeur {
  private envois: { debut: number; fin: number | null; ok: boolean; raison: string }[] = [];

  constructor(
    readonly page: Page,
    readonly frame: Frame,
    private readonly motif: RegExp,
  ) {
    const suivie = (r: { method: () => string; url: () => string }) =>
      r.method() === 'POST' && this.motif.test(new URL(r.url()).pathname);
    // Chaque réponse est rattachée à sa propre requête.
    const parRequete = new WeakMap<object, (typeof this.envois)[number]>();
    page.on('request', (r) => {
      if (!suivie(r)) return;
      const envoi = { debut: Date.now(), fin: null, ok: false, raison: '' };
      parRequete.set(r, envoi);
      this.envois.push(envoi);
    });
    page.on('requestfinished', async (r) => {
      const envoi = parRequete.get(r);
      if (!envoi) return;
      const reponse = await r.response();
      Object.assign(envoi, { fin: Date.now(), ok: Boolean(reponse?.ok()), raison: `statut ${reponse?.status()}` });
    });
    page.on('requestfailed', (r) => {
      const envoi = parRequete.get(r);
      if (envoi) Object.assign(envoi, { fin: Date.now(), ok: false, raison: r.failure()?.errorText ?? 'échec réseau' });
    });
  }

  async pret(): Promise<void> {
    await this.page.waitForTimeout(1_500);
    // La feuille prend le focus comme après un clic de l'utilisateur.
    await this.cliquer('A1');
  }

  // ------------------------------------------------------------ géométrie

  private async boite(): Promise<Point> {
    const element = await this.frame.frameElement();
    const b = await element.boundingBox();
    if (!b || b.width < 1 || b.height < 1) throw new Error('Cadre du tableur invisible : un clic tomberait à côté.');
    const canvas = await this.frame.evaluate(() => {
      const r = document.getElementById('ws-canvas')!.getBoundingClientRect();
      return { x: r.left, y: r.top };
    });
    return { x: b.x + canvas.x, y: b.y + canvas.y };
  }

  /** Centre d'une cellule à l'écran ; la feuille défile au besoin pour la montrer. */
  async point(ref: string, ou: 'centre' | 'droite' | 'bas' | 'coin' = 'centre'): Promise<Point> {
    const { ligne, colonne } = position(ref);
    const local = await this.frame.evaluate(
      ({ ligne, colonne, ou }) => {
        const w = window as any;
        const ws = w.Asc.editor.wb.getWorksheet();
        let v = ws.visibleRange;
        if (ligne < v.r1 || ligne > v.r2 - 1 || colonne < v.c1 || colonne > v.c2 - 1) {
          w.Asc.editor.wb.getWorksheet().scrollToCell?.(ligne, colonne);
          v = ws.visibleRange;
        }
        // Position calculée par l'éditeur lui-même (volets figés et défilement compris), en pixels CSS du canevas.
        const c = ws.getCellCoord(colonne, ligne);
        const x0 = c._x;
        const x1 = c._x + c._width;
        const y0 = c._y;
        const y1 = c._y + c._height;
        if (ou === 'droite') return { x: x1, y: (y0 + y1) / 2 };
        if (ou === 'bas') return { x: (x0 + x1) / 2, y: y1 };
        if (ou === 'coin') return { x: x1 - 1, y: y1 - 1 };
        return { x: (x0 + x1) / 2, y: (y0 + y1) / 2 };
      },
      { ligne, colonne, ou },
    );
    const b = await this.boite();
    return { x: b.x + local.x, y: b.y + local.y };
  }

  /** En-tête d'une colonne (« C ») ou d'une ligne (« 4 »), ou sa bordure droite / basse pour redimensionner. */
  async pointEntete(entete: string, ou: 'centre' | 'bord' = 'centre'): Promise<Point> {
    const colonne = /^[A-Z]+$/.test(entete);
    const ref = colonne ? `${entete}1` : `A${entete}`;
    const local = await this.frame.evaluate(
      ({ colonne, ou }) => {
        const ws = (window as any).Asc.editor.wb.getWorksheet();
        const r = (window as any).devicePixelRatio;
        return colonne ? { y: ws.headersHeight / 2 / r, bord: ou } : { x: ws.headersWidth / 2 / r, bord: ou };
      },
      { colonne, ou },
    );
    const b = await this.boite();
    if (colonne) {
      const p = await this.point(ref, ou === 'bord' ? 'droite' : 'centre');
      return { x: ou === 'bord' ? p.x - 1 : p.x, y: b.y + (local.y as number) };
    }
    const p = await this.point(ref, ou === 'bord' ? 'bas' : 'centre');
    return { x: b.x + (local.x as number), y: ou === 'bord' ? p.y - 1 : p.y };
  }

  // ------------------------------------------------------------ actions

  async cliquer(
    ref: string,
    options: { bouton?: 'left' | 'right'; maj?: boolean; double?: boolean } = {},
  ): Promise<void> {
    const p = await this.point(ref);
    if (options.maj) await this.page.keyboard.down('Shift');
    if (options.double) await this.page.mouse.dblclick(p.x, p.y);
    else await this.page.mouse.click(p.x, p.y, { button: options.bouton ?? 'left' });
    if (options.maj) await this.page.keyboard.up('Shift');
    await this.page.waitForTimeout(150);
  }

  /** Point où lâcher la poignée de recopie pour couvrir une cellule : au bas de la cellule, comme le fait l'œil. */
  async pointRecopie(ref: string): Promise<Point> {
    const centre = await this.point(ref);
    const bas = await this.point(ref, 'bas');
    return { x: centre.x, y: bas.y - 3 };
  }

  async glisser(de: Point, a: Point): Promise<void> {
    await this.page.mouse.move(de.x, de.y);
    await this.page.mouse.down();
    const pas = 8;
    for (let i = 1; i <= pas; i++)
      await this.page.mouse.move(de.x + ((a.x - de.x) * i) / pas, de.y + ((a.y - de.y) * i) / pas);
    await this.page.mouse.up();
    await this.page.waitForTimeout(300);
  }

  /** Sélectionne une plage A1:B3 par un glisser de la souris. */
  async selectionner(plage: string): Promise<void> {
    const [a, b = a] = plage.split(':');
    await this.glisser(await this.point(a), await this.point(b));
  }

  async cliquerEntete(entete: string, options: { bouton?: 'left' | 'right'; maj?: boolean } = {}): Promise<void> {
    const p = await this.pointEntete(entete);
    if (options.maj) await this.page.keyboard.down('Shift');
    await this.page.mouse.click(p.x, p.y, { button: options.bouton ?? 'left' });
    if (options.maj) await this.page.keyboard.up('Shift');
    await this.page.waitForTimeout(200);
  }

  /** Tape un texte comme au clavier, caractère par caractère, au rythme d'une frappe rapide (40 ms). */
  async taper(texte: string, delai = 40): Promise<void> {
    await this.page.keyboard.type(texte, { delay: delai });
  }

  async touche(touche: string, fois = 1): Promise<void> {
    for (let i = 0; i < fois; i++) await this.page.keyboard.press(touche);
    await this.page.waitForTimeout(150);
  }

  /** Saisit des valeurs à partir d'une cellule : Tab entre les colonnes, Entrée en fin de ligne, comme dans Excel. */
  async saisir(depart: string, lignes: string[][]): Promise<void> {
    await this.cliquer(depart);
    for (const ligne of lignes) {
      for (let i = 0; i < ligne.length; i++) {
        await this.taper(ligne[i]);
        await this.touche(i === ligne.length - 1 ? 'Enter' : 'Tab');
      }
    }
  }

  /** Ouvre le menu contextuel sur une cellule ou un en-tête et choisit une entrée par son libellé exact. */
  async menu(cible: { cellule: string } | { entete: string }, libelle: string): Promise<void> {
    if ('cellule' in cible) await this.cliquer(cible.cellule, { bouton: 'right' });
    else await this.cliquerEntete(cible.entete, { bouton: 'right' });
    await this.page.waitForTimeout(400);
    await this.frame.getByText(libelle, { exact: true }).filter({ visible: true }).first().click();
    await this.page.waitForTimeout(600);
  }

  /** Menu contextuel puis sous-menus : chaque libellé est survolé puis cliqué, comme à la souris. */
  async menuChemin(cible: { cellule: string } | { entete: string }, chemin: string[]): Promise<void> {
    if ('cellule' in cible) await this.cliquer(cible.cellule, { bouton: 'right' });
    else await this.cliquerEntete(cible.entete, { bouton: 'right' });
    await this.page.waitForTimeout(400);
    for (const libelle of chemin) {
      const entree = this.frame.getByText(libelle, { exact: true }).filter({ visible: true }).first();
      await entree.hover();
      await this.page.waitForTimeout(300);
      await entree.click();
      await this.page.waitForTimeout(400);
    }
    await this.page.waitForTimeout(300);
  }

  /** Bouton de la barre d'outils du tableur, par son identifiant OnlyOffice (id-toolbar-btn-…). */
  async outil(id: string): Promise<void> {
    await this.frame.locator(`#${id}`).filter({ visible: true }).first().click();
    await this.page.waitForTimeout(400);
  }

  async onglet(nom: string): Promise<void> {
    await this.frame.locator(`.ribtab a[data-tab="${nom}"]`).first().click();
    await this.page.waitForTimeout(300);
  }

  /** Affiche une feuille du classeur par son nom : un clic sur son onglet en bas, sinon l'API de l'éditeur. */
  async allerFeuille(nom: string): Promise<void> {
    const onglet = this.frame.locator('#status-tabs-scroll li').filter({ hasText: nom }).first();
    if (await onglet.isVisible().catch(() => false)) await onglet.click();
    else
      await this.frame.evaluate((n) => {
        const api = (window as any).Asc.editor;
        for (let i = 0; i < api.asc_getWorksheetsCount(); i++)
          if (api.asc_getWorksheetName(i) === n) api.asc_showWorksheet(i);
      }, nom);
    await expect
      .poll(() => this.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName()), {
        timeout: 10_000,
      })
      .toBe(nom);
  }

  /** Entrées visibles du menu contextuel ouvert. */
  async entreesMenu(motif: RegExp): Promise<string[]> {
    const tout = await this.frame.evaluate(() => {
      const vue = (window as any).SSE.getController('DocumentHolder').getView('DocumentHolder');
      return vue.ssMenu.items
        .filter((x: any) => x.cmpEl && !x.cmpEl.hasClass('hidden') && x.caption)
        .map((x: any) => `${x.caption}${x.isDisabled() ? ' (désactivé)' : ''}`);
    });
    return tout.filter((x: string) => motif.test(x));
  }

  // ------------------------------------------------------------ modèle

  /** Texte affiché de la cellule, comme l'utilisateur le voit. */
  async affiche(ref: string): Promise<string> {
    const { ligne, colonne } = position(ref);
    return this.frame.evaluate(
      ({ ligne, colonne }) =>
        (window as any).Asc.editor.wb.getWorksheet().model.getCell3(ligne, colonne).getValueWithFormat(),
      { ligne, colonne },
    );
  }

  /** Valeur brute (nombre ou texte) et formule de la cellule dans le modèle. */
  async cellule(ref: string): Promise<{ valeur: string; formule: string | null; format: string }> {
    const { ligne, colonne } = position(ref);
    return this.frame.evaluate(
      ({ ligne, colonne }) => {
        const c = (window as any).Asc.editor.wb.getWorksheet().model.getCell3(ligne, colonne);
        const formule = c.getFormula?.() || null;
        return {
          valeur: String(c.getValueWithoutFormat()),
          formule: formule ? `=${formule}` : null,
          format: c.getNumFormatStr(),
        };
      },
      { ligne, colonne },
    );
  }

  async affichees(plage: string): Promise<string[][]> {
    const [a, b = a] = plage.split(':');
    const p1 = position(a);
    const p2 = position(b);
    const lignes: string[][] = [];
    for (let r = p1.ligne; r <= p2.ligne; r++) {
      const ligne: string[] = [];
      for (let c = p1.colonne; c <= p2.colonne; c++) ligne.push(await this.affiche(`${lettre(c)}${r + 1}`));
      lignes.push(ligne);
    }
    return lignes;
  }

  async selection(): Promise<string> {
    return this.frame.evaluate(() => {
      const ws = (window as any).Asc.editor.wb.getWorksheet();
      const s = ws.model.selectionRange.getLast();
      const L = (c: number) => {
        let n = c + 1;
        let t = '';
        while (n > 0) {
          const m = (n - 1) % 26;
          t = String.fromCharCode(65 + m) + t;
          n = Math.floor((n - 1) / 26);
        }
        return t;
      };
      const a = `${L(s.c1)}${s.r1 + 1}`;
      const b = `${L(s.c2)}${s.r2 + 1}`;
      return a === b ? a : `${a}:${b}`;
    });
  }

  async celluleActive(): Promise<string> {
    return this.frame.evaluate(() => {
      const ws = (window as any).Asc.editor.wb.getWorksheet();
      const c = ws.model.selectionRange.activeCell;
      let n = c.col + 1;
      let t = '';
      while (n > 0) {
        const m = (n - 1) % 26;
        t = String.fromCharCode(65 + m) + t;
        n = Math.floor((n - 1) / 26);
      }
      return `${t}${c.row + 1}`;
    });
  }

  /** Largeur d'une colonne en caractères et hauteur d'une ligne en points, lues dans le modèle. */
  async largeur(colonne: string): Promise<number> {
    const i = position(`${colonne}1`).colonne;
    return this.frame.evaluate((i) => (window as any).Asc.editor.wb.getWorksheet().model.getColWidth(i), i);
  }

  async hauteur(ligne: number): Promise<number> {
    return this.frame.evaluate((l) => (window as any).Asc.editor.wb.getWorksheet().model.getRowHeight(l), ligne - 1);
  }

  async masquee(entete: string): Promise<boolean> {
    return this.frame.evaluate((e) => {
      const m = (window as any).Asc.editor.wb.getWorksheet().model;
      if (/^[A-Z]+$/.test(e)) {
        const i = [...e].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
        return m.getColHidden(i);
      }
      return m.getRowHidden(Number(e) - 1);
    }, entete);
  }

  async fusions(): Promise<string[]> {
    return this.frame.evaluate(() => {
      const m = (window as any).Asc.editor.wb.getWorksheet().model;
      const L = (c: number) => String.fromCharCode(65 + c);
      return m.mergeManager
        .getAll()
        .map((x: any) => `${L(x.bbox.c1)}${x.bbox.r1 + 1}:${L(x.bbox.c2)}${x.bbox.r2 + 1}`)
        .sort();
    });
  }

  async grille(): Promise<{ lignes: number; colonnes: number }> {
    return this.frame.evaluate(() => {
      const ws = (window as any).Asc.editor.wb.getWorksheet();
      return { lignes: ws.nRowsCount, colonnes: ws.nColsCount };
    });
  }

  async editionEnCours(): Promise<boolean> {
    return this.frame.evaluate(() => Boolean((window as any).Asc.editor.wb.getCellEditMode()));
  }

  // ------------------------------------------------------------ enregistrement

  /** Rien en cours : aucun envoi en vol et « Enregistré » affiché, pendant le délai d'export. Appelé avant de fermer. */
  async attendreCalme(): Promise<void> {
    const limite = Date.now() + ATTENTE_ENREGISTREMENT;
    let calmeDepuis = Date.now();
    while (Date.now() < limite) {
      const enCours = this.envois.some((e) => e.fin === null);
      const etat = await this.frame
        .evaluate(() => document.getElementById('grolot-etat')?.dataset.etat ?? null)
        .catch(() => 'saved');
      if (enCours || etat !== 'saved') calmeDepuis = Date.now();
      else if (Date.now() - calmeDepuis > CALME) return;
      await this.page.waitForTimeout(250);
    }
    throw new Error('Des modifications restent à enregistrer.');
  }

  /**
   * Attend la confirmation d'enregistrement : au moins un envoi réussi du fichier après `depuis`, l'état
   * « Enregistré » dans la barre de l'éditeur, et plus aucun envoi pendant le délai d'export de la webapp.
   */
  async attendreEnregistrement(depuis: number): Promise<void> {
    const limite = Date.now() + ATTENTE_ENREGISTREMENT;
    while (Date.now() < limite) {
      const apres = this.envois.filter((e) => e.debut >= depuis);
      const enCours = this.envois.some((e) => e.fin === null);
      const dernier = apres[apres.length - 1];
      const etat = await this.frame
        .evaluate(() => document.getElementById('grolot-etat')?.dataset.etat ?? null)
        .catch(() => null);
      if (dernier?.ok && !enCours && etat === 'saved' && Date.now() - (dernier.fin ?? 0) > CALME) return;
      // Un envoi en échec n'arrête pas tout : l'app peut annuler un envoi remplacé par un plus récent ou
      // réessayer. Seul compte un envoi réussi, suivi du calme, avant le délai.
      await this.page.waitForTimeout(250);
    }
    const echecs = this.envois.filter((e) => e.debut >= depuis && e.fin !== null && !e.ok).map((e) => e.raison);
    throw new Error(
      `Pas de confirmation d'enregistrement dans le délai${echecs.length ? ` (envois en échec : ${echecs.join(', ')})` : ''}.`,
    );
  }
}
