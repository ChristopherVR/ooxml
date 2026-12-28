import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { attribute, children } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * `shared-targets-native.vsdx` is drawn by Visio 16: a shape and a page whose cells pass their value on
 * to one cell with SETATREF, and three copies of a shape that does so on two pages. The JSON next to
 * it holds what `SetFormulas` left (`scripts/office/visio/record-visio-shared-targets.ps1`).
 */
type Cells = Record<string, { formula: string; value: string }>;
interface Case {
	readonly name: string;
	readonly pageId: number;
	readonly shapeId: number;
	readonly after: Cells;
	readonly others: Cells[];
}
const url = (name: string) => new URL(`./__fixtures__/${name}`, import.meta.url);
const native = () => new Uint8Array(readFileSync(url('shared-targets-native.vsdx')));
const { cases } = JSON.parse(readFileSync(url('shared-targets-native.json'), 'utf8')) as {
	cases: Case[];
};
const recorded = (name: string) => cases.find((item) => item.name === name)!;

/** Every sheet with a row `User.T`, by page part and shape, and the value and formula of its cells. */
async function sheets(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const found = new Map<string, (name: string) => [string | undefined, string | undefined]>();
	for (const path of Object.keys(zip.files).filter((name) =>
		/pages\/page(s|\d+)\.xml$/.test(name),
	)) {
		const root = parseXml(await zip.file(path)!.async('string')).documentElement;
		for (const node of Array.from(root.getElementsByTagName('*'))) {
			if (!/^(Shape|PageSheet)$/.test(node.localName)) continue;
			const row = children(node, 'Section')
				.filter((section) => attribute(section, 'N') === 'User')
				.flatMap((section) => children(section, 'Row'))
				.find((entry) => attribute(entry, 'N') === 'T');
			if (!row) continue;
			const id =
				node.localName === 'Shape'
					? `${/\d+/.exec(path)![0]}:${attribute(node, 'ID')}`
					: `page ${attribute(node.parentNode as Element, 'ID')}`;
			found.set(id, (name) => {
				const cell = children(name === 'User.T' ? row : node, 'Cell').find(
					(entry) => attribute(entry, 'N') === (name === 'User.T' ? 'Value' : name),
				);
				return [attribute(cell, 'V'), attribute(cell, 'F')];
			});
		}
	}
	return found;
}

describe('values that several cells pass on', () => {
	it('gives two colors that go to one cell the later one, as Visio does', async () => {
		const { shapeId, pageId, after } = recorded('two colors');
		const edit: VisioEdit = {
			type: 'format-shape',
			pageId: String(pageId),
			shapeId: String(shapeId),
			fillColor: '#c8140a',
			lineColor: '#140ac8',
		};
		const cells = (await sheets((await editVsdx(native(), [edit])).bytes)).get(`1:${shapeId}`)!;
		expect(after['User.T']!.formula).toBe('RGB(20,10,200)');
		expect(cells('User.T')).toEqual(['#140ac8', 'RGB(20,10,200)']);
		expect(cells('FillForegnd')).toEqual(['#140ac8', 'SETATREF(User.T)']);
		expect(cells('LineColor')).toEqual(['#140ac8', 'SETATREF(User.T)']);
	});
	it('gives a page whose width and height go to one cell the later one', async () => {
		const { pageId, after } = recorded('page size');
		const { bytes } = await editVsdx(native(), [
			{ type: 'set-page-size', pageId: String(pageId), width: 12, height: 7 },
		]);
		const cells = (await sheets(bytes)).get(`page ${pageId}`)!;
		for (const name of ['PageWidth', 'PageHeight'])
			expect([Number(cells(name)[0]), cells(name)[1]], name).toEqual([
				Number.parseFloat(after[name]!.value),
				'SETATREF(User.T)',
			]);
		expect(Number(cells('User.T')[0])).toBe(7);
	});
	it('formats one of several copies and leaves the others', async () => {
		const { pageId, shapeId, after, others } = recorded('one of the copies');
		const before = await sheets(native());
		const { bytes } = await editVsdx(native(), [
			{ type: 'format-shape', pageId: String(pageId), shapeId: String(shapeId), lineWeight: 3 },
		]);
		const copies = [...(await sheets(bytes))].filter(
			([, cells]) => cells('LineWeight')[1] === 'SETATREF(User.T)',
		);
		expect(copies).toHaveLength(1 + others.length);
		expect(others.every((cells) => cells['User.T']!.formula === '1 pt')).toBe(true);
		for (const [id, cells] of copies)
			for (const name of ['LineWeight', 'User.T'])
				if (id === `1:${shapeId}`)
					expect(Number(cells(name)[0]) * 72, name).toBeCloseTo(
						Number.parseFloat(after[name]!.value),
						9,
					);
				else expect(cells(name), id).toEqual(before.get(id)!(name));
	});
	it('refuses when another page reads the cell that takes the value', async () => {
		const passes = (formula: string, id: string) =>
			`<Shapes>${shape(
				id,
				cell('Width', 1) +
					cell('Height', 1) +
					cell('LineWeight', 0.02, formula) +
					rectangle +
					section('User', `<Row N="T">${cell('Value', 0.02)}</Row>`),
			)}</Shapes>`;
		const bytes = await fixture({
			pages: [
				{ id: '0', contents: passes('SETATREF(User.T)', '1') },
				{ id: '1', contents: passes('SETATREF(Pages[Page 1]!Sheet.1!User.T)', '7') },
			],
		});
		await expect(
			editVsdx(bytes, [{ type: 'format-shape', pageId: '0', shapeId: '1', lineWeight: 3 }]),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY' });
	});
});
