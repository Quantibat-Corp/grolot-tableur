#!/bin/sh
# Lance le banc de parité avec les chemins du poste de développement (surchargeables).
cd "$(dirname "$0")/../.." || exit 1
: "${GROLOT_WEBAPP_DIR:?GROLOT_WEBAPP_DIR : webapp avec l'app de bureau locale construite}"
: "${GROLOT_API_DIR:?GROLOT_API_DIR : worktree de l'API locale}"
: "${GROLOT_E2E_IDENTIFIANTS:?GROLOT_E2E_IDENTIFIANTS : dossier des fichiers email et password du compte e2e local}"
exec npx playwright test -c playwright.grolot-parite.config.ts "$@"
