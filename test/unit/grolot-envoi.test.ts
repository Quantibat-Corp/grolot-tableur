import { expect, it, vi } from 'vitest';
import { feuilleVide } from '../../lib/grolot/ombre';
import { PontGrolot } from '../../lib/grolot/pont';
import { feuilleLue } from './feuille-lue';

const ecran = vi.hoisted(() => ({ feuilles: [] as { id: string; nom: string; lue: any }[] }));
vi.mock('../../lib/grolot/editeur', async (origine) => ({
  ...(await origine<object>()),
  feuilles: () => ecran.feuilles.map(({ id, nom, lue }) => ({ getId: () => id, getName: () => nom, lue })),
  lireFeuille: (ws: any) => ({ ...ws.lue, id: ws.getId(), nom: ws.getName() }),
}));

it('envoie les noms, puis les feuilles ajoutées, puis les formules qui les citent par leur feuille', () => {
  const envoyer = vi.fn();
  const pont = new PontGrolot(envoyer) as any;
  Object.assign(pont, { lie: true, toutSale: true, win: () => ({ Asc: { editor: {} } }) });
  pont.ombre.feuilles.push(feuilleVide('metre', 'ws1', 'Métré'), feuilleVide('annexe', 'ws2', 'Annexe'));
  ecran.feuilles = [
    { id: 'ws1', nom: 'Métré', lue: feuilleLue({ '0:0': { t: 'n', v: '3', f: '=Minute!A1+Notes!A1+Autre!A1' } }) },
    { id: 'ws2', nom: 'Minute', lue: feuilleLue({}) },
    { id: 'ws3', nom: 'Notes', lue: feuilleLue({ '0:0': { t: 'n', v: '1' } }) },
    { id: 'ws4', nom: 'Autre', lue: feuilleLue({ '0:0': { t: 'n', v: '1' } }) },
  ];
  pont.vider();
  const ops = envoyer.mock.calls[0][1].operations;
  expect(ops.slice(0, 3).map(({ op, nom, position }: any) => [op, nom, position])).toEqual([
    ['feuille.modifier', 'Minute', undefined],
    ['feuille.creer', 'Notes', 2],
    ['feuille.creer', 'Autre', 3],
  ]);
  expect(ops.filter(({ nom }: any) => nom)).toHaveLength(3);
  const formules = ops.find(({ op, feuille }: any) => op === 'cellules.ecrire' && feuille === 'metre');
  expect(formules.noms).toEqual({ Minute: 'annexe', Notes: ops[1].id, Autre: ops[2].id });
});
