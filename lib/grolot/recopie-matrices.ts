// Recopier une formule à étendue fixe (Ctrl+Maj+Entrée), à la poignée, par Ctrl+D ou Ctrl+R. Le moteur posait la copie comme
// une saisie dans la langue de l'éditeur : en français, une formule à virgule décimale ou à plusieurs arguments n'était pas
// recopiée du tout, sans rien dire.

import { enReposant } from './formules';

const MARQUE = Symbol.for('grolot.recopie-matrices');

/** Corrige la recopie du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerRecopieMatrices(win: any): boolean {
  const plages = win?.AscCommonExcel?.Range?.prototype;
  if (!plages?.promote) return false;
  if (plages[MARQUE]) return true;
  const { promote: recopier } = plages;
  plages.promote = function (this: any, ...args: unknown[]) {
    return enReposant(win, () => recopier.apply(this, args));
  };
  plages[MARQUE] = true;
  return true;
}
