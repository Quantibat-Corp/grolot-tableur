// Poignée de recopie comme dans Excel et Google Sheets : la recopie va jusqu'à la cellule sous le pointeur.
// Le moteur arrondit à la moitié de la cellule (une cellule n'est prise qu'une fois sa moitié dépassée), si bien
// qu'une poignée lâchée au milieu de la dernière cellule s'arrête à celle d'avant.

const MARQUE = Symbol.for('grolot.poignee');

/** Argument « arrondi à la moitié » de _findColUnderCursor et _findRowUnderCursor : retiré pendant le glisser de la poignée. */
export function sousLePointeur<T extends (...args: any[]) => any>(trouver: T): T {
  return function (this: unknown, position: number, restreint: unknown, _moitie?: unknown, ...reste: unknown[]) {
    return trouver.call(this, position, restreint, false, ...reste);
  } as T;
}

export function installerPoignee(win: any): boolean {
  const vue = win?.Asc?.editor?.wb?.getWorksheet?.();
  const proto = vue && Object.getPrototypeOf(vue);
  if (!proto || typeof proto.changeSelectionFillHandle !== 'function') return false;
  if (proto[MARQUE]) return true;
  const origine = proto.changeSelectionFillHandle;
  proto.changeSelectionFillHandle = function (this: any, ...args: unknown[]) {
    const colonne = this._findColUnderCursor;
    const ligne = this._findRowUnderCursor;
    const propres = [Object.hasOwn(this, '_findColUnderCursor'), Object.hasOwn(this, '_findRowUnderCursor')];
    this._findColUnderCursor = sousLePointeur(colonne);
    this._findRowUnderCursor = sousLePointeur(ligne);
    try {
      return origine.apply(this, args);
    } finally {
      // Les méthodes d'origine reprennent la main.
      if (propres[0]) this._findColUnderCursor = colonne;
      else delete this._findColUnderCursor;
      if (propres[1]) this._findRowUnderCursor = ligne;
      else delete this._findRowUnderCursor;
    }
  };
  proto[MARQUE] = true;
  return true;
}
