// Noms de feuilles cités dans une formule. Le moteur écrivait sans guillemets un nom qui porte une apostrophe ou un emoji
// (`=L'été!B4`) : il ne savait plus relire sa propre formule, `#NOM?` à l'écran et la formule perdue dans Grolot. Il en
// laissait aussi sans guillemets là où Excel en demande (`N°1`, `R1C1`). Des guillemets de trop ne changent rien.

const MARQUE = Symbol.for('grolot.noms-cites');

/** Nom qui se passe de guillemets partout : lettres, chiffres, point et soulignement, sauf une adresse ou un booléen. */
const SIMPLE = /^(?!(?:(?:R\d*)?(?:C\d*)?|TRUE|FALSE)$)[\p{L}_][\p{L}\p{Nd}_.]*$/iu;

/** Corrige la règle du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerNomsCites(win: any): boolean {
  const regle = win?.AscCommon?.rx_test_ws_name;
  if (!regle?.test) return false;
  if (regle[MARQUE]) return true;
  const seSuffit = regle.test;
  regle.test = function (this: any, nom: string) {
    return SIMPLE.test(nom) && seSuffit.call(this, nom);
  };
  regle[MARQUE] = true;
  return true;
}
