import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildXml, parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { attribute, children } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * `replaced-format-formulas-native.vsdx` is drawn by Visio 16, and the JSON next to it holds what
 * `Shape.SetFormulas` (without its override flag), `Characters.CharProps` and `ParaProps`, the Bold
 * command and `Page.ResizeToFitContents` left in each cell that had a formula
 * (`scripts/office/visio/record-visio-replaced-format-formulas.ps1`).
 */
interface Recorded {
	readonly [cell: string]: { readonly formula: string; readonly value: number };
}
interface Case {
	readonly operation: 'formulas' | 'characters' | 'paragraphs' | 'bold' | 'fit' | 'page-formulas';
	readonly name: string;
	readonly cell: string;
	readonly shapeId?: string;
	readonly pageId?: string;
	readonly readerId?: string;
	readonly before: Recorded;
	readonly after: Recorded;
	readonly readerAfter?: Recorded;
}
const url = (name: string) => new URL(`./__fixtures__/${name}`, import.meta.url);
const native = () => new Uint8Array(readFileSync(url('replaced-format-formulas-native.vsdx')));
const { cases } = JSON.parse(readFileSync(url('replaced-format-formulas-native.json'), 'utf8')) as {
	cases: Case[];
};

const FORMATS: Record<string, Record<string, unknown>> = {
	LineWeight: { type: 'format-shape', lineWeight: 3 },
	FillForegnd: { type: 'format-shape', fillColor: '#ff8000' },
	LinePattern: { type: 'format-shape', linePattern: 4 },
	'Char.Size': { type: 'format-text', fontSize: 18 },
	'Char.Color': { type: 'format-text', fontColor: '#ff0000' },
	'Char.Style': { type: 'format-text', bold: true },
	'Para.HorzAlign': { type: 'format-text', horizontalAlign: 'left' },
};
const command = (item: Case) =>
	({
		...(item.pageId
			? {
					type: 'set-page-size',
					pageId: item.pageId,
					width: item.operation === 'fit' ? item.after['PageWidth']!.value : 12,
					height: item.after['PageHeight']!.value,
				}
			: { pageId: '0', shapeId: item.shapeId, ...FORMATS[item.cell] }),
	}) as unknown as VisioEdit;

/**
 * The recorded drawing with only the formulas of `item`: a formula of another case that cannot be
 * followed might read what the edit changes, and refuses it.
 */
async function alone(item: Case): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(native());
	const path = 'visio/pages/page1.xml';
	const root = parseXml(await zip.file(path)!.async('string')).documentElement;
	const shapes = children(root, 'Shapes')[0]!;
	for (const node of children(shapes, 'Shape'))
		if (!['1', item.shapeId].includes(attribute(node, 'ID'))) shapes.removeChild(node);
	zip.file(path, buildXml(root));
	const pages = parseXml(await zip.file('visio/pages/pages.xml')!.async('string')).documentElement;
	for (const page of children(pages, 'Page'))
		if (attribute(page, 'ID') !== item.pageId)
			cellOf(children(page, 'PageSheet')[0]!, 'PageWidth').removeAttribute('F');
	zip.file('visio/pages/pages.xml', buildXml(pages));
	return zip.generateAsync({ type: 'uint8array' });
}

const part = async (bytes: Uint8Array, path: string) =>
	parseXml(await (await JSZip.loadAsync(bytes)).file(path)!.async('string')).documentElement;
const named = (nodes: Element[], name: string) =>
	nodes.find((node) => attribute(node, 'N') === name);
function cellOf(sheet: Element, name: string): Element {
	const [first, last] = name.split('.') as [string, string?];
	const holder = last
		? children(
				named(
					children(sheet, 'Section'),
					{ Char: 'Character', Para: 'Paragraph' }[first] ?? first,
				)!,
				'Row',
			).find((row) => first !== 'User' || attribute(row, 'N') === last)!
		: sheet;
	return named(children(holder, 'Cell'), first === 'User' ? 'Value' : (last ?? name))!;
}
async function shapeCell(bytes: Uint8Array, path: string, shapeId: string, name: string) {
	const root = await part(bytes, path);
	const sheet = Array.from(root.getElementsByTagName('*')).find(
		(node) => node.localName === 'Shape' && attribute(node, 'ID') === shapeId,
	)!;
	return cellOf(sheet, name);
}
async function pageCell(bytes: Uint8Array, pageId: string, name: string) {
	const page = children(await part(bytes, 'visio/pages/pages.xml'), 'Page').find(
		(node) => attribute(node, 'ID') === pageId,
	)!;
	return cellOf(children(page, 'PageSheet')[0]!, name);
}

async function pagePath(bytes: Uint8Array, pageId: string) {
	const page = children(await part(bytes, 'visio/pages/pages.xml'), 'Page').find(
		(node) => attribute(node, 'ID') === pageId,
	)!;
	const id = Array.from(children(page, 'Rel')[0]!.attributes).find(
		(entry) => entry.localName === 'id',
	)!.value;
	const relation = Array.from(
		(await part(bytes, 'visio/pages/_rels/pages.xml.rels')).children,
	).find((node) => attribute(node, 'Id') === id)!;
	return `visio/pages/${attribute(relation, 'Target')}`;
}

const title = (item: Case) => `${item.operation} ${item.cell} ${item.name}`;
const table = (items: Case[]) => items.map((item) => [title(item), item] as const);
/** Visio keeps the formula: a guard around all of it. */
const guarded = (item: Case) => /^guard(-cell)?$/.test(item.name);
/** Visio writes the value into the formula or the cell it names. */
const takes = (item: Case) => /^(bound|setatref)$/.test(item.name);
const replaced = cases.filter((item) => !guarded(item) && !takes(item));

describe('formatting a cell that holds a formula', () => {
	it('records that Visio replaces every formula but a guard around all of it', () => {
		expect(cases).toHaveLength(102);
		for (const item of replaced)
			expect(item.after[item.cell]!.formula, title(item)).toMatch(
				/^(RGB\(255,128,0\)|[\d.]+( (in|pt))?)$/,
			);
		for (const item of cases.filter(guarded))
			expect(item.after[item.cell]!.formula).toBe(item.before[item.cell]!.formula);
	});
	it.each(table(replaced.filter((item) => item.shapeId)))(
		'%s: the new value replaces the formula',
		async (_, item) => {
			const { bytes } = await editVsdx(await alone(item), [command(item)]);
			const saved = await shapeCell(bytes, 'visio/pages/page1.xml', item.shapeId!, item.cell);
			// As with a move, a cell that already has the asked value is left alone.
			if (item.cell === 'Char.Style' && item.before[item.cell]!.value === 1) {
				expect(attribute(saved, 'F')).toBeTruthy();
				return;
			}
			// A colour is written as a formula of its own.
			if (/Color|Fill/.test(item.cell)) expect(attribute(saved, 'F')).toMatch(/^RGB\([\d,]+\)$/);
			else expect(attribute(saved, 'F')).toBeUndefined();
			if (/LineWeight|LinePattern|Size|HorzAlign/.test(item.cell))
				expect(Number(attribute(saved, 'V'))).toBeCloseTo(item.after[item.cell]!.value, 9);
			else expect(attribute(saved, 'V')).not.toBe(String(item.before[item.cell]!.value));
		},
	);
	it.each(table(replaced.filter((item) => item.pageId)))(
		'%s: the new size replaces the formula and what reads it follows',
		async (_, item) => {
			const { bytes } = await editVsdx(await alone(item), [command(item)]);
			for (const name of ['PageWidth', 'PageHeight']) {
				const saved = await pageCell(bytes, item.pageId!, name);
				expect(attribute(saved, 'F'), name).toBeUndefined();
				expect(Number(attribute(saved, 'V')), name).toBeCloseTo(item.after[name]!.value, 9);
			}
			const page = cases.filter((entry) => entry.pageId).indexOf(item) + 2;
			const reader = await shapeCell(
				bytes,
				`visio/pages/page${page}.xml`,
				item.readerId!,
				'User.Follow',
			);
			expect(Number(attribute(reader, 'V'))).toBeCloseTo(
				item.readerAfter!['User.Follow']!.value,
				9,
			);
			expect(attribute(reader, 'F')).toBeTruthy();
		},
	);
	it.each(table(cases.filter(guarded)))(
		'%s: refuses without touching the file',
		async (_, item) => {
			const bytes = await alone(item);
			const before = bytes.slice();
			await expect(editVsdx(bytes, [command(item)])).rejects.toMatchObject({
				code: 'EDIT_PROTECTED_CELL',
			});
			expect(bytes).toEqual(before);
		},
	);

	/** A formula as either side spells it: `3 pt`, `3PT` and `0.0416IN` are one value. */
	const plain = (formula: string | undefined) =>
		formula
			?.replace(/\s+/g, '')
			.replace(/([\d.]+)(PT|IN)\b/gi, (_, value, unit) =>
				(Number(value) / (/pt/i.test(unit) ? 72 : 1)).toFixed(9),
			)
			.toUpperCase();
	it.each(table(cases.filter(takes)))('%s: goes where Visio writes it', async (_, item) => {
		const { bytes } = await editVsdx(await alone(item), [command(item)]);
		const read = (name: string) =>
			item.pageId
				? pageCell(bytes, item.pageId, name)
				: shapeCell(bytes, 'visio/pages/page1.xml', item.shapeId!, name);
		const saved = await read(item.cell);
		// The Bold command adds to the style; CharProps, which was recorded, sets it.
		const style = item.cell === 'Char.Style';
		const recorded = item.after[item.cell]!;
		if (item.name === 'setatref') {
			expect(attribute(saved, 'F')).toBe(recorded.formula.replace(/\s/g, ''));
			const target = /\((.*)\)/.exec(recorded.formula)![1]!;
			const passed = await read(target);
			expect(attribute(passed, 'V')).toBe(attribute(saved, 'V'));
			if (/^RGB/.test(item.after[target]!.formula)) {
				expect(attribute(passed, 'F')).toBe(item.after[target]!.formula);
				expect(attribute(passed, 'U')).toBe('COLOR');
			} else if (!style && target !== 'User.Tint')
				expect(Number(attribute(passed, 'V'))).toBeCloseTo(item.after[target]!.value, 9);
		} else if (!style) {
			expect(plain(attribute(saved, 'F'))).toBe(plain(recorded.formula));
			expect(Number(attribute(saved, 'V'))).toBeCloseTo(recorded.value, 9);
			if (item.readerAfter)
				expect(
					Number(
						attribute(
							await shapeCell(
								bytes,
								await pagePath(bytes, item.pageId!),
								item.readerId!,
								'User.Follow',
							),
							'V',
						),
					),
				).toBeCloseTo(item.readerAfter['User.Follow']!.value, 9);
		} else expect(attribute(saved, 'F')).toBe(`BOUND(${attribute(saved, 'V')},0,FALSE,0,30)`);
	});

	/** `width` and `height` of the page, in the fixture's own cells. */
	const page = (contents: string, pageCells?: string, width?: string) =>
		fixture({
			pages: [
				{ id: '0', contents: `<Shapes>${contents}</Shapes>`, ...(pageCells && { pageCells }) },
			],
			edit: async (zip) => {
				if (!width) return;
				const path = 'visio/pages/pages.xml';
				const xml = await zip.file(path)!.async('string');
				zip.file(path, xml.replace(cell('PageWidth', 8.5), width));
			},
		});
	const box = (cells: string) =>
		shape('1', cell('Width', 2) + cell('Height', 1) + cells + rectangle);
	const user = (value: string) => `<Section N="User"><Row N="To">${value}</Row></Section>`;
	const weight: VisioEdit = { type: 'format-shape', pageId: '0', shapeId: '1', lineWeight: 3 };
	it.each([
		['LineWeight', 'SETATREF(User.To)', user(cell('Value', 0.02, 'GUARD(1 pt)')), weight],
		['LineWeight', 'SETATREF(User.To)', user(cell('Value', 0.02, 'SETATREF(User.To)')), weight],
		['LineWeight', 'SETATREF(Sheet.2!User.To)', '', weight],
		['LineWeight', 'SETATREF(User.Missing)', '', weight],
		['LineWeight', 'BOUND(0.02 in,0,FALSE,0 in,User.To)', user(cell('Value', 1)), weight],
	] as [string, string, string, VisioEdit][])(
		'refuses %s F="%s" when the value cannot be written',
		async (name, formula, rows, edit) => {
			const bytes = await page(box(cell(name, 0.02, formula) + rows));
			await expect(editVsdx(bytes, [edit])).rejects.toMatchObject({ code: 'EDIT_PROTECTED_CELL' });
		},
	);
	it.each(['Sheet.1!User.To', 'Sheet.1!User.To.Value', 'SETATREF(Sheet.1!User.To)'])(
		'works out a shape on the page whose %s reads the cell that takes the value',
		async (formula) => {
			const bytes = await page(
				box(cell('LineWeight', 0.02, 'SETATREF(User.To)') + user(cell('Value', 0.02))) +
					shape('2', cell('Width', 1) + cell('Height', 1) + cell('LineWeight', 0.02, formula)),
			);
			const { bytes: after } = await editVsdx(bytes, [weight]);
			const follower = await shapeCell(after, 'visio/pages/page1.xml', '2', 'LineWeight');
			expect(Number(attribute(follower, 'V'))).toBeCloseTo(3 / 72, 12);
			expect(attribute(follower, 'F')).toBe(formula);
		},
	);
	it('writes the value as it is where arithmetic surrounds a SETATREF', async () => {
		const bytes = await page(
			box(cell('LineWeight', 0.02, 'SETATREF(User.To)*2') + user(cell('Value', 0.01))),
		);
		const { bytes: after } = await editVsdx(bytes, [weight]);
		const read = async (name: string) =>
			Number(attribute(await shapeCell(after, 'visio/pages/page1.xml', '1', name), 'V'));
		expect(await read('User.To')).toBeCloseTo(3 / 72, 12);
		expect(await read('LineWeight')).toBeCloseTo(6 / 72, 12);
	});
	it('sizes a page beside a shape that passes its line weight on', async () => {
		const bytes = await page(
			box(cell('LineWeight', 0.02, 'SETATREF(User.To)') + user(cell('Value', 0.02))),
			cell('PageScale', 1) +
				cell('DrawingScale', 1) +
				cell('DrawingSizeType', 3) +
				cell('DrawingResizeType', 0),
		);
		const { bytes: after } = await editVsdx(bytes, [
			{ type: 'set-page-size', pageId: '0', width: 9, height: 7 },
		]);
		expect(attribute(await shapeCell(after, 'visio/pages/page1.xml', '1', 'LineWeight'), 'F')).toBe(
			'SETATREF(User.To)',
		);
	});
	it('works out another formula that reads the formatted cell', async () => {
		const bytes = await page(
			box(
				cell('LineWeight', 0.02, 'Width*0.01') +
					section('User', `<Row N="Twice">${cell('Value', 0.04, 'LineWeight*2')}</Row>`),
			),
		);
		const { bytes: after } = await editVsdx(bytes, [weight]);
		const twice = await shapeCell(after, 'visio/pages/page1.xml', '1', 'User.Twice');
		expect(Number(attribute(twice, 'V'))).toBeCloseTo(6 / 72, 12);
		expect(attribute(twice, 'F')).toBe('LineWeight*2');
	});
	it('ends a page width that follows the height, also when its value stays', async () => {
		const settings =
			cell('PageScale', 1) +
			cell('DrawingScale', 1) +
			cell('DrawingSizeType', 3) +
			cell('DrawingResizeType', 0);
		const follows = cell('PageWidth', 22, 'PageHeight*2');
		const { bytes } = await editVsdx(await page(box(''), settings, follows), [
			{ type: 'set-page-size', pageId: '0', width: 22, height: 5 },
		]);
		const width = await pageCell(bytes, '0', 'PageWidth');
		expect([attribute(width, 'V'), attribute(width, 'F')]).toEqual(['22', undefined]);
		expect(attribute(await pageCell(bytes, '0', 'PageHeight'), 'V')).toBe('5');
	});
	it('refuses a page scale that follows another cell while only the size changes', async () => {
		const settings =
			cell('PageScale', 1, 'PageHeight/11') + cell('DrawingScale', 1) + cell('DrawingSizeType', 3);
		await expect(
			editVsdx(await page(box(''), settings), [
				{ type: 'set-page-size', pageId: '0', width: 9, height: 5 },
			]),
		).rejects.toMatchObject({ code: 'EDIT_PROTECTED_CELL' });
	});
});
