import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { attribute, children } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * `replaced-formulas-native.vsdx` is drawn by Visio 16, and the JSON next to it holds what its
 * `Shape.SetCenter` left in each moved shape and in the shape that reads its PinX
 * (`scripts/office/visio/record-visio-replaced-formulas.ps1`).
 */
interface Recorded {
	readonly [cell: string]: { readonly formula: string; readonly value: number };
}
interface Case {
	readonly name: string;
	readonly shapeId: string;
	readonly readerId: string;
	readonly x: number;
	readonly y: number;
	readonly after: Recorded;
	readonly readerAfter: Recorded;
}
const url = (name: string) => new URL(`./__fixtures__/${name}`, import.meta.url);
const native = () => new Uint8Array(readFileSync(url('replaced-formulas-native.vsdx')));
const { cases } = JSON.parse(readFileSync(url('replaced-formulas-native.json'), 'utf8')) as {
	cases: Case[];
};
const move = (item: Pick<Case, 'shapeId' | 'x' | 'y'>): VisioEdit => ({
	type: 'move-shape',
	pageId: '0',
	shapeId: item.shapeId,
	x: item.x,
	y: item.y,
});

async function read(bytes: Uint8Array, shapeId: string, name: string) {
	const zip = await JSZip.loadAsync(bytes);
	const root = parseXml(await zip.file('visio/pages/page1.xml')!.async('string')).documentElement;
	const found = Array.from(root.getElementsByTagName('*')).find(
		(node) => node.localName === 'Shape' && attribute(node, 'ID') === shapeId,
	)!;
	const [first, rowName] = name.split('.') as [string, string | undefined];
	const cells = rowName
		? children(
				children(
					children(found, 'Section').find((node) => attribute(node, 'N') === first),
					'Row',
				).find((node) => attribute(node, 'N') === rowName),
				'Cell',
			).filter((node) => attribute(node, 'N') === 'Value')
		: children(found, 'Cell').filter((node) => attribute(node, 'N') === first);
	return { value: Number(attribute(cells[0]!, 'V')), formula: attribute(cells[0]!, 'F') };
}

describe('a plain edit of a cell that holds a formula', () => {
	const kept = new Set(['guard', 'setatref']);
	const replaced = cases.filter((item) => !kept.has(item.name));
	it('has a recorded case for each formula kind', () => {
		expect(replaced.map((item) => item.name)).toEqual([
			'own-cell',
			'other-sheet',
			'page-sheet',
			'inner-guard',
			'lookup',
		]);
	});
	it.each(replaced)('moves $name as Visio does', async (item) => {
		const { bytes } = await editVsdx(native(), [move(item)]);
		for (const name of ['PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY'])
			expect((await read(bytes, item.shapeId, name)).value, name).toBeCloseTo(
				item.after[name]!.value,
				9,
			);
		for (const name of ['User.Follow', 'User.Next']) {
			const saved = await read(bytes, item.readerId, name);
			expect(saved.value, name).toBeCloseTo(item.readerAfter[name]!.value, 9);
			expect(saved.formula, name).toBeTruthy();
		}
	});
	it('writes the value in place of the formula', async () => {
		const { bytes } = await editVsdx(native(), [move({ ...replaced[0]!, x: 5 })]);
		expect(await read(bytes, replaced[0]!.shapeId, 'PinX')).toEqual({
			value: 5,
			formula: undefined,
		});
	});
	it.each(cases.filter((item) => kept.has(item.name)))(
		'refuses $name, whose formula Visio keeps',
		async (item) => {
			expect(item.after['PinX']!.formula).not.toMatch(/^[\d.]+ in$/);
			const bytes = native();
			const before = bytes.slice();
			await expect(editVsdx(bytes, [move(item)])).rejects.toMatchObject({
				code: 'EDIT_PROTECTED_CELL',
			});
			expect(bytes).toEqual(before);
		},
	);
	it('resizes over a formula and recalculates what reads the size', async () => {
		const bytes = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape(
						'1',
						cell('PinX', 3) +
							cell('PinY', 3) +
							cell('Width', 2, 'User.Size*2') +
							cell('Height', 1) +
							cell('LocPinX', 1, 'Width*0.5') +
							cell('LocPinY', 0.5, 'Height*0.5') +
							section('User', `<Row N="Size">${cell('Value', 1)}</Row>`) +
							rectangle,
					)}</Shapes>`,
				},
			],
		});
		const saved = await editVsdx(bytes, [
			{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 4, height: 1 },
		]);
		expect(await read(saved.bytes, '1', 'Width')).toEqual({ value: 4, formula: undefined });
		expect(await read(saved.bytes, '1', 'LocPinX')).toEqual({ value: 2, formula: 'Width*0.5' });
		expect((await read(saved.bytes, '1', 'User.Size')).value).toBe(1);
	});
});
