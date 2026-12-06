// Banc de parité du tableur Grolot (docs/grolot/parite-tableur.md) : l'app de bureau réelle, pilotée par Playwright
// Electron, contre l'API locale. Un seul worker : une app, une étude de test, des pièces créées par scénario.
import { join } from 'node:path';
import { defineConfig } from '@playwright/test';

// Dossier de travail du banc (GROLOT_PARITE_DIR) : deux bancs lancés côte à côte ne mêlent ni résultats ni rapport.
const travail = process.env.GROLOT_PARITE_DIR ?? '.artifacts/grolot-parite';

export default defineConfig({
  testDir: 'test/grolot-parite',
  testMatch: /.*\.spec\.ts$/,
  globalSetup: './test/grolot-parite/preparer.ts',
  workers: 1,
  fullyParallel: false,
  retries: 0,
  timeout: 180_000,
  expect: { timeout: 10_000 },
  outputDir: join(travail, 'resultats'),
  reporter: [['list'], ['json', { outputFile: join(travail, 'rapport.json') }]],
  use: { trace: 'retain-on-failure', screenshot: 'only-on-failure' },
});
