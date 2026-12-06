// Formules partagées écrites avec leurs espaces d'origine (écart ART-04 du banc de parité).
//
// À l'enregistrement, le moteur écrit une formule partagée par blocs de 64 x 64 cellules. Chaque bloc qui ne
// commence pas à la cellule d'origine reçoit une formule décalée, reconstruite depuis sa forme analysée : les
// espaces tombent (« TEXT(C94, B94) » devient « TEXT(C94,B94) »). On repart du texte d'origine et on n'y remplace
// que les références décalées, une fois vérifié que les deux écritures ne diffèrent que par ces références ; au
// moindre doute, la formule du moteur reste.

type Jeton = { texte: string; mot: boolean; debut: number; fin: number };

const OPERATEURS = new Set('(),;+-*/^&=<>{}%'.split(''));

/** Jetons hors espaces : chaînes, noms de feuille entre apostrophes, opérateurs, et mots (références, noms, nombres). */
function jetons(formule: string): Jeton[] | null {
  const liste: Jeton[] = [];
  let i = 0;
  while (i < formule.length) {
    const c = formule[i]!;
    if (/\s/.test(c)) {
      i++;
      continue;
    }
    const debut = i;
    if (c === '"' || c === "'") {
      i++;
      for (;;) {
        if (i >= formule.length) return null;
        if (formule[i] === c) {
          if (formule[i + 1] === c) i += 2;
          else {
            i++;
            break;
          }
        } else i++;
      }
      liste.push({ texte: formule.slice(debut, i), mot: false, debut, fin: i });
      continue;
    }
    if (OPERATEURS.has(c)) {
      i++;
      liste.push({ texte: c, mot: false, debut, fin: i });
      continue;
    }
    while (
      i < formule.length &&
      !/\s/.test(formule[i]!) &&
      !OPERATEURS.has(formule[i]!) &&
      formule[i] !== '"' &&
      formule[i] !== "'"
    )
      i++;
    liste.push({ texte: formule.slice(debut, i), mot: true, debut, fin: i });
  }
  return liste;
}

/**
 * Formule décalée écrite comme l'originale : `origine` est le texte de la cellule d'origine (espaces compris),
 * `origineMoteur` sa forme reconstruite par le moteur et `decaleeMoteur` la forme reconstruite du bloc. Renvoie
 * `null` quand les écritures diffèrent par autre chose que les espaces et les mots décalés.
 */
export function garderEspaces(origine: string, origineMoteur: string, decaleeMoteur: string): string | null {
  const base = jetons(origine);
  const moteur = jetons(origineMoteur);
  const decalee = jetons(decaleeMoteur);
  if (!base || !moteur || !decalee) return null;
  if (base.length !== moteur.length || base.length !== decalee.length) return null;
  let resultat = '';
  let curseur = 0;
  for (let k = 0; k < base.length; k++) {
    const jeton = base[k]!;
    if (jeton.texte !== moteur[k]!.texte) return null;
    const remplacant = decalee[k]!;
    if (remplacant.texte !== jeton.texte && !(jeton.mot && remplacant.mot)) return null;
    resultat += origine.slice(curseur, jeton.debut) + remplacant.texte;
    curseur = jeton.fin;
  }
  resultat += origine.slice(curseur);
  return resultat === decaleeMoteur ? null : resultat;
}

const MARQUE = Symbol.for('grolot.formules-partagees');

/** Enveloppe l'écriture des formules du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerFormulesPartagees(win: any): boolean {
  const proto = win?.AscCommonExcel?.InitSaveManager?.prototype;
  const origine = proto?.PrepareFormulaToWrite;
  if (typeof origine !== 'function') return false;
  if (origine[MARQUE]) return true;
  const enveloppe = function (this: unknown, cellule: any) {
    const ecrite = origine.call(this, cellule);
    try {
      const analysee = cellule?.getFormulaParsed?.();
      const partage = analysee?.getShared?.();
      const ailleurs = partage && (cellule.nRow !== partage.base.nRow || cellule.nCol !== partage.base.nCol);
      if (ecrite && ecrite.ref && ailleurs && typeof ecrite.formula === 'string') {
        const gardee = garderEspaces(String(analysee.getFormulaRaw()), String(analysee.assemble(true)), ecrite.formula);
        if (gardee) ecrite.formula = gardee;
      }
    } catch {
      // La formule du moteur reste.
    }
    return ecrite;
  };
  (enveloppe as any)[MARQUE] = true;
  proto.PrepareFormulaToWrite = enveloppe;
  return true;
}

/** Le moteur charge son écrivain après l'ouverture du document : l'enveloppe se pose dès qu'il est là. */
export function installerFormulesPartageesDesQuePret(cadre: () => any, essais = 600, delai = 200): void {
  if (installerFormulesPartagees(cadre()) || essais <= 0) return;
  setTimeout(() => installerFormulesPartageesDesQuePret(cadre, essais - 1, delai), delai);
}
