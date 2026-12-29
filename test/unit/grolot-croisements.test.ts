import { describe, expect, it } from 'vitest';
import { croiserLaPile, inverse, type Remaniement } from '../../lib/grolot/croisements';
import type { Structure } from '../../lib/grolot/ombre';

const ajout = (position: number, nombre: number, ws = 'f'): Structure => ({ type: 'lignes+', ws, position, nombre });
const retrait = (debut: number, fin: number, ws = 'f'): Structure => ({ type: 'lignes-', ws, debut, fin });

/** Lignes d'une feuille après ces changements ; une ligne ajoutée porte le nom de celui qui l'ajoute. */
const jouer = (lignes: string[], gestes: (Structure | null)[], nom: string): string[] =>
  gestes.reduce((etat, geste) => {
    if (!geste) return etat;
    return 'position' in geste
      ? etat.toSpliced(geste.position, 0, ...Array.from({ length: geste.nombre }, (_, rang) => `${nom}${rang}`))
      : etat.toSpliced(geste.debut, geste.fin - geste.debut + 1);
  }, lignes);

/** Un geste défait, que Grolot précède : tel qu'il se refait, et ce que Grolot a changé tel qu'il se joue après lui. */
const traverser = (geste: Structure, autres: Structure[]) => {
  const croises = croiserLaPile([geste], 0, autres);
  return croises && { geste: croises.remaniements[0], autres: croises.etats[1] };
};

const LIGNES = Array.from({ length: 6 }, (_, rang) => `l${rang}`);
/** Tous les ajouts et tous les retraits possibles dans une feuille de `taille` lignes. */
const tous = (taille: number): Structure[] => [
  ...Array.from({ length: taille + 1 }, (_, position) => [1, 2].map((nombre) => ajout(position, nombre))).flat(),
  ...Array.from({ length: taille }, (_, debut) =>
    Array.from({ length: taille - debut }, (_, rang) => retrait(debut, debut + rang)),
  ).flat(),
];
const tailleApres = (taille: number, geste: Structure) =>
  'position' in geste ? taille + geste.nombre : taille - (geste.fin - geste.debut + 1);

describe('un geste d’ici et ce que Grolot a changé sans lui', () => {
  it('donne la même feuille dans un ordre ou dans l’autre', () => {
    let refuses = 0;
    for (const geste of tous(6))
      for (const premier of tous(6))
        for (const second of [null, ...tous(tailleApres(6, premier)).filter((_, rang) => rang % 3 === 0)]) {
          const autres = second ? [premier, second] : [premier];
          const croises = traverser(geste, autres);
          if (!croises) {
            refuses += 1;
            continue;
          }
          const apres = jouer(jouer(LIGNES, autres, 'eux'), [croises.geste], 'ici');
          expect(apres, JSON.stringify({ geste, autres, croises })).toEqual(
            jouer(jouer(LIGNES, [geste], 'ici'), croises.autres, 'eux'),
          );
        }
    expect(refuses).toBeGreaterThan(0);
  });

  it('refuse seulement un ajout au milieu de ce qu’un geste retire', () => {
    expect(traverser(retrait(2, 4), [ajout(3, 1)])).toBeNull();
    expect(traverser(retrait(2, 4), [ajout(2, 1)])).not.toBeNull();
    expect(traverser(retrait(2, 4), [ajout(5, 1)])).not.toBeNull();
    // Le premier retrait le vide : la suite ne le concerne plus.
    expect(traverser(retrait(2, 4), [retrait(1, 5), ajout(1, 3)])).toEqual({
      geste: null,
      autres: [retrait(1, 2), ajout(1, 3)],
    });
  });

  /**
   * Deux retraits de lignes voisines, défaits l'un après l'autre : elles reviennent dans l'ordre d'origine. Une ligne qui
   * était entre celles d'ici revient sous elles : Ctrl+Z les rend d'un bloc.
   */
  it('rend à leur rang les lignes retirées de deux côtés au même endroit', () => {
    const rendre = (lignes: string[], { position, ordre }: Remaniement & { position: number }) =>
      lignes.toSpliced(position, 0, ...ordre!.map((rang) => LIGNES[rang]));
    const parties = (rangs: number[]) => {
      const suites: [number, number][] = [];
      for (const rang of rangs) {
        const derniere = suites.at(-1);
        if (derniere?.[1] === rang - 1) derniere[1] = rang;
        else suites.push([rang, rang]);
      }
      return suites;
    };
    let [rendues, separees] = [0, 0];
    for (let retirees = 1; retirees < 3 ** 6; retirees += 1) {
      const sort = LIGNES.map((_, rang) => Math.floor(retirees / 3 ** rang) % 3);
      const rangsDe = (qui: number) => sort.flatMap((celui, rang) => (celui === qui ? [rang] : []));
      const [ici, eux, restantes] = [rangsDe(1), rangsDe(2), rangsDe(0)];
      const place = (rang: number) => restantes.filter((autre) => autre < rang).length;
      const ajoutDe = (rangs: number[]) =>
        ({ ...ajout(place(rangs[0]), rangs.length), ordre: rangs }) as Remaniement & { position: number };
      // Une seule place par retrait : ses lignes se suivaient une fois les autres parties.
      if (!ici.length || !eux.length) continue;
      if ([ici, eux].some((rangs) => new Set(rangs.map(place)).size > 1)) continue;
      const croises = croiserLaPile([ajoutDe(ici)], 0, [ajoutDe(eux)]);
      rendues += 1;
      const entre = eux.some((rang) => ici[0] < rang && rang < ici.at(-1)!);
      if (entre) separees += 1;
      const attendues = entre
        ? [...eux.filter((rang) => rang < ici[0]), ...ici, ...eux.filter((rang) => rang > ici[0])]
        : LIGNES.map((_, rang) => rang).filter((rang) => sort[rang]);
      const enOrdre = LIGNES.map((_, rang) => rang)
        .filter((rang) => !sort[rang])
        .toSpliced(place(ici[0]), 0, ...attendues)
        .map((rang) => LIGNES[rang]);
      const depart = restantes.map((rang) => LIGNES[rang]);
      const geste = croises!.remaniements[0] as Remaniement & { position: number };
      expect(rendre(rendre(depart, ajoutDe(eux)), geste).length).toBe(6);
      const apres = [ajoutDe(ici), ...(croises!.etats[1] as (Remaniement & { position: number })[])];
      expect(apres.reduce(rendre, depart), JSON.stringify({ ici, eux })).toEqual(
        place(ici[0]) === place(eux[0]) ? enOrdre : LIGNES,
      );
      if (parties(eux).length === 1 && !entre) expect(rendre(rendre(depart, ajoutDe(eux)), geste)).toEqual(LIGNES);
    }
    expect([rendues > 100, separees > 10]).toEqual([true, true]);
  });

  it('garde une pile entière juste, gestes faits et gestes défaits', () => {
    let graine = 7;
    const hasard = (n: number) => {
      graine = (graine * 1103515245 + 12345) % 2147483648;
      return Math.floor((graine / 2147483648) * n);
    };
    const suite = (taille: number, nombre: number) => {
      const gestes: Structure[] = [];
      for (let reste = taille; gestes.length < nombre && reste > 0; reste = tailleApres(reste, gestes.at(-1)!))
        gestes.push(tous(reste)[hasard(tous(reste).length)]);
      return gestes;
    };
    let justes = 0;
    for (let tour = 0; tour < 4_000; tour += 1) {
      const pile = suite(6, 4);
      const present = hasard(pile.length + 1);
      // Lignes nommées par le geste qui les ajoute, quel que soit leur rang dans l'ajout.
      const feuilles = [LIGNES];
      pile.forEach((geste, rang) => feuilles.push(jouer(feuilles[rang], [geste], `g${rang}-`)));
      const recues = suite(feuilles[present].length, 1 + hasard(3));
      const croises = croiserLaPile(pile, present, recues);
      if (!croises) continue;
      expect(croises.etats[present]).toEqual(recues);
      const sansRang = (lignes: string[]) => lignes.map((nom) => nom.replace(/-\d+$/, ''));
      const apres = feuilles.map((lignes, etat) => jouer(lignes, croises.etats[etat], 'eux-'));
      pile.forEach((_, rang) =>
        expect(
          sansRang(jouer(apres[rang], [croises.remaniements[rang]], `g${rang}-`)),
          JSON.stringify({ pile, present, recues, croises }),
        ).toEqual(sansRang(apres[rang + 1])),
      );
      justes += 1;
    }
    expect(justes).toBeGreaterThan(2_000);
  });

  it('laisse les autres feuilles et l’autre sens', () => {
    const colonnes: Structure = { type: 'colonnes-', ws: 'f', debut: 0, fin: 1 };
    expect(traverser(ajout(1, 1), [retrait(0, 3, 'g'), colonnes])).toEqual({
      geste: ajout(1, 1),
      autres: [retrait(0, 3, 'g'), colonnes],
    });
  });

  it('se défait par son inverse', () => {
    for (const geste of tous(6)) expect(inverse(inverse(geste))).toEqual(geste);
    expect(inverse(retrait(4, 6))).toEqual(ajout(4, 3));
  });
});
