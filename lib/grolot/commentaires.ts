// Fils de commentaires de Grolot (StudyComment) montrés comme commentaires du tableur : ce qu'en sait le tableur,
// sans l'éditeur. La source reste Grolot : un fil n'est jamais une note de case (`n`), et chaque commentaire de
// Grolot porte sa marque dans ses données (`grolot:fil:<id>`, `grolot:reponse:<id>`), qui le distingue d'une note.

/** Réponse d'un fil, telle que Grolot la sert. */
export type ReponseFil = { id: string; auteur: string; date: string; texte: string };

/** Fil de Grolot, sur une case désignée par ses identifiants. */
export type Fil = {
  id: string;
  feuille: string;
  ligne: string;
  colonne: string;
  auteur: string;
  date: string;
  texte: string;
  resolu: boolean;
  reponses: ReponseFil[];
};

/** Ce que l'utilisateur a fait sur un fil depuis le dernier envoi de Grolot, montré sans attendre sa réponse. */
export type Affichage = { resolu: boolean; envoyees: { auteur: string; date: number | null; texte: string }[] };

/** Commentaire tel que l'éditeur le montre, réduit à ce qui compte pour le comparer. */
export type VueCommentaire = {
  marque: string;
  auteur: string;
  date: number | null;
  texte: string;
  resolu: boolean;
  reponses: { marque: string; auteur: string; date: number | null; texte: string }[];
};

const PREFIXE = 'grolot:';
const FIL = `${PREFIXE}fil:`;
const REPONSE = `${PREFIXE}reponse:`;
const ENVOYEE = `${PREFIXE}envoyee:`;

export const marqueFil = (id: string) => `${FIL}${id}`;
export const marqueReponse = (id: string) => `${REPONSE}${id}`;
export const marqueEnvoyee = (rang: number) => `${ENVOYEE}${rang}`;

const donnees = (commentaire: any): string => {
  const valeur = commentaire?.asc_getUserData?.() ?? commentaire?.m_sUserData;
  return typeof valeur === 'string' ? valeur : '';
};

/** Identifiant du fil de Grolot porté par ce commentaire de l'éditeur ; null pour une note ou un autre commentaire. */
export function filDe(commentaire: any): string | null {
  const marque = donnees(commentaire);
  return marque.startsWith(FIL) && marque.length > FIL.length ? marque.slice(FIL.length) : null;
}

/** Réponse posée par Grolot, ou déjà envoyée à Grolot, plutôt que réponse tout juste écrite dans le tableur. */
export const reponseConnue = (reponse: any): boolean => donnees(reponse).startsWith(PREFIXE);

/** Date ISO en millisecondes ; null si elle ne se lit pas. */
export function millisecondes(date: string): number | null {
  const ms = Date.parse(date);
  return Number.isNaN(ms) ? null : ms;
}

const texte = (valeur: unknown): valeur is string => typeof valeur === 'string';

/** Fils reçus de Grolot, débarrassés de ce qui est mal formé ; un identifiant en double ne compte qu'une fois. */
export function lireFils(payload: unknown): Fil[] {
  const brut = (payload ?? {}) as Record<string, any>;
  const vus = new Set<string>();
  const fils: Fil[] = [];
  for (const f of Array.isArray(brut.fils) ? brut.fils : []) {
    if (![f?.id, f?.feuille, f?.ligne, f?.colonne, f?.texte].every(texte) || vus.has(f.id)) continue;
    vus.add(f.id);
    fils.push({
      id: f.id,
      feuille: f.feuille,
      ligne: f.ligne,
      colonne: f.colonne,
      auteur: texte(f.auteur) ? f.auteur : '',
      date: texte(f.date) ? f.date : '',
      texte: f.texte,
      resolu: f.resolu === true,
      reponses: (Array.isArray(f.reponses) ? f.reponses : [])
        .filter((r: any) => texte(r?.id) && texte(r?.texte))
        .map((r: any) => ({
          id: r.id,
          auteur: texte(r.auteur) ? r.auteur : '',
          date: texte(r.date) ? r.date : '',
          texte: r.texte,
        })),
    });
  }
  return fils;
}

/** Commentaire voulu pour ce fil : celui de Grolot, avec ce que l'utilisateur a fait depuis son dernier envoi. */
export function vueVoulue(fil: Fil, affichage?: Affichage): VueCommentaire {
  return {
    marque: marqueFil(fil.id),
    auteur: fil.auteur,
    date: millisecondes(fil.date),
    texte: fil.texte,
    resolu: affichage?.resolu ?? fil.resolu,
    reponses: [
      ...fil.reponses.map((r) => ({
        marque: marqueReponse(r.id),
        auteur: r.auteur,
        date: millisecondes(r.date),
        texte: r.texte,
      })),
      ...(affichage?.envoyees ?? []).map((r, rang) => ({ marque: marqueEnvoyee(rang), ...r })),
    ],
  };
}

const dateLue = (commentaire: any): number | null => {
  const brute = commentaire?.asc_getOnlyOfficeTime?.() ?? commentaire?.sOOTime;
  const ms = typeof brute === 'string' && brute !== '' ? Number(brute) : NaN;
  return Number.isFinite(ms) ? ms : null;
};

/** Commentaire de l'éditeur réduit à ce qui se compare. */
export function vueLue(commentaire: any): VueCommentaire {
  const reponses: any[] = commentaire?.aReplies ?? [];
  return {
    marque: donnees(commentaire),
    auteur: String(commentaire?.asc_getUserName?.() ?? ''),
    date: dateLue(commentaire),
    texte: String(commentaire?.asc_getText?.() ?? ''),
    resolu: Boolean(commentaire?.asc_getSolved?.()),
    reponses: reponses.map((r) => ({
      marque: donnees(r),
      auteur: String(r?.asc_getUserName?.() ?? ''),
      date: dateLue(r),
      texte: String(r?.asc_getText?.() ?? ''),
    })),
  };
}

/** Même sens : mêmes textes, auteurs, dates, résolution et réponses dans le même ordre. */
export const memeVue = (a: VueCommentaire, b: VueCommentaire): boolean => JSON.stringify(a) === JSON.stringify(b);

/**
 * Ce que l'utilisateur vient de faire sur un fil : réponses écrites dans le tableur (sans marque de Grolot) et
 * changement de résolution par rapport à ce qui est montré. Toute autre différence (texte changé, réponse retirée)
 * n'est pas permise et sera remise.
 */
export function gestes(lu: any, affichage: Affichage): { reponses: Affichage['envoyees']; resolu: boolean | null } {
  const vue = vueLue(lu);
  const reponses = ((lu?.aReplies ?? []) as any[])
    .map((r, rang) => ({ r, rang }))
    .filter(({ r }) => !reponseConnue(r))
    .map(({ rang }) => vue.reponses[rang])
    .filter((r) => r.texte.trim() !== '')
    .map(({ auteur, date, texte }) => ({ auteur, date, texte }));
  return { reponses, resolu: vue.resolu !== affichage.resolu ? vue.resolu : null };
}
