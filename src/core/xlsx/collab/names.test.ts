import { describe, expect, it } from 'vitest';
import type { DefinedName, Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { type NameEntry, nameKey } from './names';
import { type Peer, peer, sync } from './test-support/peers';

const bookWith = (...definedNames: DefinedName[]): Workbook =>
	Object.assign(createWorkbook({ sheets: ['Data', 'Other'] }), { definedNames });
const namesOf = ({ edit }: Peer) => edit.workbook.definedNames;
const mapOf = ({ doc }: Peer) => doc.getMap<unknown>('xlsx:names');
function put(p: Peer, key: string, entry: object): void {
	p.doc.transact(() => mapOf(p).set(key, entry), 'other program');
}

describe('defined names of a room', () => {
	it.each<[string, string, unknown]>([
		['a cell', '!a1', { n: 'A1', f: '1' }],
		['a cell in the R1C1 style', '!r1c1', { n: 'R1C1', f: '1' }],
		['a character XML cannot carry', '!a\ufffe', { n: 'a\ufffe', f: '1' }],
		['a space', '!a b', { n: 'a b', f: '1' }],
		['another key', '!b', { n: 'a', f: '1' }],
		['a formula that is too long', '!a', { n: 'a', f: '1'.repeat(8193) }],
		['a comment that is no text', '!a', { n: 'a', f: '1', c: {} }],
		['a sheet that is no key', '!a', { n: 'a', f: '1', k: 1 }],
		['nothing', '!a', null],
	])('leaves a name with %s in the room as it is', (_label, key, entry) => {
		const a = peer(bookWith({ name: 'Rate', formula: '0.2' }), undefined, 1);
		put(a, key, entry as object);
		expect(namesOf(a)).toEqual([{ name: 'Rate', formula: '0.2' }]);
		expect(a.leftOut).toContain('names.entry');
		a.edit.setDefinedName({ name: 'Other', formula: '1' });
		expect(mapOf(a).get(key)).toEqual(entry);
		expect(a.errors).toEqual([]);
	});

	it('takes only the attributes a name has in a file', () => {
		const a = peer(bookWith(), undefined, 1);
		const x = { 'a="1" b': 'c', name: 'Other', localSheetId: '5', help: 'Text', xlm: 1 };
		put(a, '!mine', { n: 'Mine', f: '1', x } satisfies Omit<NameEntry, 'x'> & { x: object });
		expect(namesOf(a)).toEqual([{ name: 'Mine', formula: '1', extra: { help: 'Text' } }]);
	});

	it('keeps a name the room cannot carry with the peer whose file has it', () => {
		const odd = { name: 'Old name', formula: '1', localSheet: 1 };
		const a = peer(bookWith(odd, { name: '5x', formula: '2' }), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		expect(b.edit.workbook.definedNames).toEqual([]);
		b.edit.setDefinedName({ name: 'Shared', formula: '3' });
		b.edit.moveSheet(1, 0);
		sync(a, b);
		expect(a.edit.workbook.sheets.map((sheet) => sheet.name)).toEqual(['Other', 'Data']);
		expect(namesOf(a)).toEqual([
			{ name: 'Shared', formula: '3' },
			{ ...odd, localSheet: 0 },
			{ name: '5x', formula: '2' },
		]);
		b.edit.deleteSheet(0);
		sync(a, b);
		expect(namesOf(a).map(({ name }) => name)).toEqual(['Shared', '5x']);
		expect(mapOf(b).size).toBe(1);
	});

	it('still shares the names Excel keeps for itself', () => {
		const area = { name: '_xlnm.Print_Area', formula: 'Data!$A$1:$B$2', localSheet: 0 };
		const a = peer(bookWith(area), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		expect(namesOf(b)).toEqual([area]);
		const [key] = [...mapOf(a).keys()];
		const scope = (mapOf(a).get(key!) as NameEntry).k;
		expect(key).toBe(nameKey(area.name, scope));
	});
});
