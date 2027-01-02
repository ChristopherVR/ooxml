import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * `followed-formulas-native.json` holds every cell that Visio 16 saved differently after one edit,
 * for the drawings next to it (`scripts/office/visio/record-visio-followed-formulas.ps1`): a line
 * weight of 4 pt, a fill of RGB(200,40,60), a move by 2.25 and 1 inches, an east handle dragged one
 * inch and a turn by 20 degrees.
 */
interface Saved {
	readonly V: string;
	readonly U?: string;
	readonly F?: string;
}
interface Case {
	readonly operation: string;
	readonly kind?: string;
	readonly name?: string;
	readonly drawing?: string;
	readonly pageId: string;
	readonly shapeId: string;
	/** `<shape>|<cell>` or `<shape>|<section>|<row>|<cell>`; `null` for a cell Visio removed. */
	readonly changed: Readonly<Record<string, Saved | null>>;
}
const file = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url)));
const recorded = JSON.parse(new TextDecoder().decode(file('followed-formulas-native.json'))) as {
	cases: Case[];
	charts: Case[];
};
const title = (item: Case) =>
	[item.operation, item.kind, item.name, item.drawing, item.shapeId].filter(Boolean).join(' ');
const named = (items: readonly Case[]) => items.map((item) => [title(item), item] as const);

const isShape = (node: Element) => node.localName === 'Shape';
/** The saved cells of page `id`, by the names the recording uses. */
async function savedCells(bytes: Uint8Array, id: string): Promise<Map<string, Element>> {
	const zip = await JSZip.loadAsync(bytes);
	const xml = async (path: string) =>
		parseXml(await zip.file(path)!.async('string')).documentElement;
	const page = children(await xml('visio/pages/pages.xml'), 'Page').find(
		(node) => attribute(node, 'ID') === id,
	)!;
	const link = Array.from(children(page, 'Rel')[0]!.attributes).find(
		(item) => item.localName === 'id',
	)!.value;
	const target = children(await xml('visio/pages/_rels/pages.xml.rels'), 'Relationship').find(
		(node) => attribute(node, 'Id') === link,
	)!;
	const root = await xml(`visio/pages/${attribute(target, 'Target')}`);
	const found = new Map<string, Element>();
	for (const node of Array.from(root.getElementsByTagName('*')).filter(isShape)) {
		const shapeId = attribute(node, 'ID')!;
		for (const item of children(node, 'Cell'))
			found.set(`${shapeId}|${attribute(item, 'N')}`, item);
		for (const part of children(node, 'Section')) {
			const index = attribute(part, 'IX');
			const name = `${attribute(part, 'N')}${index === undefined ? '' : `:${index}`}`;
			for (const row of children(part, 'Row'))
				for (const item of children(row, 'Cell'))
					found.set(
						[
							shapeId,
							name,
							attribute(row, 'N') ?? attribute(row, 'IX') ?? '',
							attribute(item, 'N'),
						].join('|'),
						item,
					);
		}
	}
	return found;
}

async function command(bytes: Uint8Array, item: Case): Promise<VisioEdit> {
	const target = { pageId: item.pageId, shapeId: item.shapeId };
	if (item.operation === 'weight') return { type: 'format-shape', ...target, lineWeight: 4 };
	if (item.operation === 'fill') return { type: 'format-shape', ...target, fillColor: '#c8283c' };
	const page = (await parseVsdx(bytes)).pages.find(({ id }) => id === item.pageId)!;
	const drawn = page.shapes.find(({ id }) => id === item.shapeId)!;
	const { pinX, pinY, angle } = drawn.rotation!;
	if (item.operation.endsWith('move'))
		return { type: 'move-shape', ...target, x: pinX + 2.25, y: pinY + 1 };
	if (item.operation.endsWith('resize'))
		return {
			type: 'resize-shape',
			...target,
			width: drawn.width + 1,
			height: drawn.height,
			anchor: { x: 0, y: 0.5 },
		};
	return { type: 'rotate-shape', ...target, angle: angle + Math.PI / 9 };
}

/** What the edit leaves in the cells Visio changed, and that it changed no other one. */
async function matches(bytes: Uint8Array, item: Case) {
	const before = await savedCells(bytes, item.pageId);
	const saved = await editVsdx(bytes, [await command(bytes, item)]);
	const after = await savedCells(saved.bytes, item.pageId);
	for (const [name, native] of Object.entries(item.changed)) {
		const own = after.get(name);
		if (!native) {
			expect(own, name).toBeUndefined();
			continue;
		}
		const value = attribute(own, 'V')!;
		if (Number.isFinite(Number(native.V)))
			expect(Number(value), name).toBeCloseTo(Number(native.V), 6);
		else expect(value, name).toBe(native.V);
		// A formula that Visio keeps stays, and `Inh` marks the refreshed cache of an inherited one.
		if (native.F === 'Inh') expect(attribute(own, 'F'), name).toBe('Inh');
	}
	for (const [name, node] of after) {
		// The gradient and transparency of a plain fill are stated, which Visio leaves to the style.
		if (name in item.changed || /Fill(Pattern|GradientEnabled|ForegndTrans)$/.test(name)) continue;
		const old = before.get(name);
		const [was, is] = [attribute(old, 'V'), attribute(node, 'V')];
		if (was !== is) expect(Number(is), name).toBeCloseTo(Number(was), 6);
	}
	expect(saved.diagnostics.filter(({ code }) => code === 'FORMULA_STALE')).toEqual([]);
}

describe('what follows an edit by formula is saved as Visio 16 saves it', () => {
	const native = () => file('followed-formulas-native.vsdx');
	it('has a recording of each kind of edit', () => {
		expect(recorded.cases).toHaveLength(41);
		expect(recorded.charts).toHaveLength(31);
	});
	it.each(named(recorded.cases.filter(({ name }) => name !== 'guarded-both')))(
		'%s',
		async (_, item) => matches(native(), item),
	);
	it('refuses a move that two guarded pins stop, where Visio changes nothing', async () => {
		const item = recorded.cases.find(({ name }) => name === 'guarded-both')!;
		expect(item.changed).toEqual({});
		await expect(editVsdx(native(), [await command(native(), item)])).rejects.toMatchObject({
			code: 'EDIT_PROTECTED_CELL',
		});
	});
	it.each(named(recorded.charts))('%s', async (_, item) =>
		matches(file(`${item.drawing!}.vsdx`), item),
	);
});

const size = cell('Width', 2) + cell('Height', 1);
const box = (id: string, x: number, extra = '', pin?: string) =>
	shape(id, cell('PinX', x, pin) + cell('PinY', 2) + size + extra + rectangle);
const stencil = (id: string, extra: string) => shape(id, extra, 'Type="Shape" Master="4"');
const definition = (extra = '') =>
	shape(
		'5',
		cell('PinX', 1) +
			cell('PinY', 1) +
			cell('Width', 2) +
			cell('Height', 1, 'Width*0.5') +
			cell('LocPinX', 1, 'Width*0.5') +
			cell('LocPinY', 0.5, 'Height*0.5') +
			extra +
			rectangle,
		'Type="Shape"',
	);
const user = (name: string, value: number, formula?: string) =>
	`<Row N="${name}">${cell('Value', value, formula)}</Row>`;
const drawing = (...shapes: string[]) =>
	fixture({
		pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }],
		masters: [{ id: '4', shapes: definition() }],
	});
const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '1', x: 5, y: 2 };
const resize: VisioEdit = {
	type: 'resize-shape',
	pageId: '0',
	shapeId: '1',
	width: 3,
	height: 1,
	anchor: { x: 0, y: 0.5 },
};
const values = async (bytes: Uint8Array, ...names: string[]) => {
	const found = await savedCells(bytes, '0');
	return names.map((name) => Number(attribute(found.get(name), 'V')));
};

describe('shapes that follow an edit by formula', () => {
	it('passes a size through a stencil shape to an ordinary one', async () => {
		const bytes = await drawing(
			box('1', 2),
			stencil('2', cell('PinX', 5) + cell('PinY', 5) + cell('Width', 3, 'Sheet.1!Width*1.5')),
			box('3', 3.5, '', 'Sheet.2!Height+2'),
		);
		const saved = await editVsdx(bytes, [resize]);
		expect(await values(saved.bytes, '2|Width', '2|Height', '3|PinX')).toEqual([4.5, 2.25, 4.25]);
		expect(saved.changedParts).toEqual(['visio/pages/page1.xml']);
	});
	it('follows the size of a stencil shape and a size typed in the ShapeSheet window', async () => {
		const stencils = await drawing(
			stencil('1', cell('PinX', 5) + cell('PinY', 5)),
			stencil('2', cell('PinX', 3, 'Sheet.1!Width+1') + cell('PinY', 1)),
		);
		expect(await values((await editVsdx(stencils, [resize])).bytes, '2|PinX')).toEqual([4]);
		const typed = await editVsdx(await drawing(box('1', 2), box('2', 3, '', 'Sheet.1!Width+1')), [
			{ type: 'set-sheet-cell', pageId: '0', shapeId: '1', cell: 'Width', formula: '4 in' },
		]);
		expect(await values(typed.bytes, '2|PinX')).toEqual([5]);
	});
	it('works out each edit of a transaction on the one before it', async () => {
		const bytes = await drawing(
			box('1', 2),
			stencil('2', cell('PinX', 4, 'Sheet.1!PinX*2') + cell('PinY', 5)),
		);
		const saved = await editVsdx(bytes, [move, { ...move, x: 3 }]);
		expect(await values(saved.bytes, '1|PinX', '2|PinX')).toEqual([3, 6]);
	});
	it.each([
		[
			'a connector',
			[
				box('1', 2),
				stencil(
					'2',
					cell('PinX', 4, 'Sheet.1!PinX*2') +
						cell('BeginX', 1) +
						cell('BeginY', 1) +
						cell('EndX', 2) +
						cell('EndY', 2),
				),
			],
		],
		[
			'a container',
			[
				box('1', 2),
				stencil(
					'2',
					cell('PinX', 4, 'Sheet.1!PinX*2') +
						section(
							'User',
							'<Row N="msvStructureType"><Cell N="Value" V="Container" U="STR"/></Row>',
						),
				),
			],
		],
		[
			'a function this editor does not know',
			[box('1', 2), stencil('2', cell('PinX', 4) + cell('Width', 2, 'NOSUCH(Sheet.1!PinX)'))],
		],
		[
			'a shape that the moved one follows in turn',
			[
				shape('1', cell('PinX', 2) + cell('PinY', 2, 'Sheet.2!PinX-1') + size + rectangle),
				stencil('2', cell('PinX', 3, 'Sheet.1!PinX+1') + cell('PinY', 5)),
			],
		],
		[
			'a circle',
			[
				box('1', 2),
				stencil('2', cell('PinX', 4, 'Sheet.1!PinX+Sheet.3!PinY-1') + cell('PinY', 5)),
				stencil('3', cell('PinX', 1) + cell('PinY', 3, 'Sheet.2!PinX-1')),
			],
		],
	])('refuses a move that %s follows, and writes nothing', async (_, shapes) => {
		const bytes = await drawing(...shapes);
		const before = bytes.slice();
		await expect(editVsdx(bytes, [move])).rejects.toMatchObject({
			code: expect.stringMatching(/^(EDIT_|UNSUPPORTED_)/),
		});
		expect(bytes).toEqual(before);
	});
	it('refuses when a circle of line weights follows the edited one', async () => {
		const weight = (formula: string) => cell('LineWeight', 0.01, formula);
		const bytes = await drawing(
			box('1', 2, cell('LineWeight', 0.01)),
			box('2', 4, weight('Sheet.1!LineWeight+Sheet.3!LineWeight')),
			box('3', 6, weight('Sheet.2!LineWeight*2')),
		);
		await expect(
			editVsdx(bytes, [{ type: 'format-shape', pageId: '0', shapeId: '1', lineWeight: 3 }]),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY' });
	});
	it('still refuses what another page or the page sheet reads', async () => {
		const weight: VisioEdit = { type: 'format-shape', pageId: '0', shapeId: '1', lineWeight: 3 };
		const own = `<Shapes>${box('1', 2, cell('LineWeight', 0.01))}</Shapes>`;
		const reader = (formula: string) => section('User', user('W', 0.01, formula));
		for (const pages of [
			[{ id: '0', contents: own, pageCells: reader('Sheet.1!LineWeight') }],
			[
				{ id: '0', contents: own },
				{
					id: '1',
					contents: `<Shapes>${box('1', 2, reader('Pages[Page 1]!Sheet.1!LineWeight'))}</Shapes>`,
				},
			],
		])
			await expect(editVsdx(await fixture({ pages }), [weight])).rejects.toMatchObject({
				code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
			});
	});
	it('works out a part of a stencil shape that the master ties to the format', async () => {
		const bytes = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${stencil('1', cell('PinX', 5) + cell('PinY', 5))}</Shapes>`,
				},
			],
			masters: [
				{
					id: '4',
					shapes: definition(
						cell('FillForegnd', '#ffffff') +
							cell('FillPattern', 1) +
							cell('LineColor', '#ffffff', 'FillForegnd'),
					),
				},
			],
		});
		const saved = await editVsdx(bytes, [
			{ type: 'format-shape', pageId: '0', shapeId: '1', fillColor: '#ff0000' },
		]);
		const line = (await savedCells(saved.bytes, '0')).get('1|LineColor');
		expect([attribute(line, 'V'), attribute(line, 'F')]).toEqual(['#ff0000', 'Inh']);
	});
});
