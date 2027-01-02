import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { savedCells, unlikeVisio, type RecordedEdit } from './followed-edit-test-fixtures';
import { attribute } from './sheet';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * Followers that are hard to reach, as Visio 16 saves them (`follower-reach-native.json`, recorded
 * by `scripts/office/visio/record-visio-follower-reach.ps1`): a line glued to a part that follows, a
 * container that follows and is looked up, typed cells and a member without a master shape.
 */
const file = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url)));
const native = () => file('follower-reach-native.vsdx');
const { cases } = JSON.parse(new TextDecoder().decode(file('follower-reach-native.json'))) as {
	cases: RecordedEdit[];
};
const WEIGHT = String(4 / 72);
const weight = (shapeId = '1', pageId = '0'): VisioEdit => ({
	type: 'format-shape',
	pageId,
	shapeId,
	lineWeight: 4,
});
/** The value and formula of each cell after the edit. */
async function after(bytes: Uint8Array, edit: VisioEdit, pageId: string, ...names: string[]) {
	const found = await savedCells((await editVsdx(bytes, [edit])).bytes, pageId);
	return names.map((name) => [
		attribute(found.get(name), 'V'),
		...(found.get(name)?.hasAttribute('F') ? [attribute(found.get(name), 'F')] : []),
	]);
}

const related = (kind: number, ...ids: string[]) =>
	cell(
		'Relationships',
		0,
		`SUM(DEPENDSON(${[kind, ...ids.map((id) => `Sheet.${id}!SheetRef()`)].join(',')}))`,
	);
const size = cell('Width', 2) + cell('Height', 1);
const box = (id: string, extra = '') =>
	shape(id, cell('PinX', 2) + cell('PinY', 2) + size + extra + rectangle);
const stencil = (id: string, extra = '', master = '4') =>
	shape(id, cell('PinX', 5) + cell('PinY', 5) + extra, `Type="Shape" Master="${master}"`);
/** A group of the page with a part that no shape of its master stands behind. */
const odd = (id: string, extra: string, master: string) =>
	shape(
		id,
		`${cell('PinX', 5)}${cell('PinY', 5)}${extra}<Shapes>${box(`${id}0`)}</Shapes>`,
		`Type="Group" Master="${master}"`,
	);
const user = (name: string, value: number, formula = '') =>
	section('User', `<Row N="${name}">${cell('Value', value, formula)}</Row>`);
const definition = (extra = '', sizes = size) =>
	shape('5', cell('PinX', 1) + cell('PinY', 1) + sizes + extra + rectangle, 'Type="Shape"');
const line = cell('LineWeight', 0.01);
const drawing = (...pages: string[]) =>
	fixture({
		pages: pages.map((shapes, id) => ({
			id: String(id),
			contents: `<Shapes>${shapes}</Shapes>`,
		})),
		masters: [
			{
				id: '4',
				shapes: definition(
					cell('LineWeight', 0.02, 'IFERROR(CONTAINERSHEETREF(1)!LineWeight,0.02)') +
						user('T', 1, 'CONTAINERSHEETREF(1)!User.T'),
				),
			},
			{ id: '6', shapes: definition() },
			{
				id: '8',
				shapes: definition(
					'',
					cell('Width', 2) + cell('Height', 1, 'CONTAINERSHEETREF(1)!Width/2'),
				),
			},
		],
	});

describe('followers that are hard to reach', () => {
	it.each(cases.map((item) => [`${item.operation}: ${item.name}`, item] as const))(
		'saves as Visio 16 does, %s',
		async (_, item) => expect(await unlikeVisio(native(), item)).toEqual([]),
	);
	it('finds the lookup that a member of a following container takes from its master', async () => {
		// Visio writes the lookup on the page when it saves; here the page leaves it to the master.
		const zip = await JSZip.loadAsync(native());
		const path = 'visio/pages/page2.xml';
		const page = await zip.file(path)!.async('string');
		const inherited = page.replace(/<Cell N='LineWeight'[^>]*CONTAINERSHEETREF[^>]*\/>/, '');
		expect(inherited).not.toBe(page);
		zip.file(path, inherited);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const names = ['1|LineWeight', '2|LineWeight', '3|LineWeight'];
		const { pageId } = cases.find(({ name }) => name === 'following container')!;
		const values = await after(bytes, weight('1', pageId), pageId, ...names);
		expect(values.map(([value]) => Number(value).toFixed(9))).toEqual(
			names.map(() => Number(WEIGHT).toFixed(9)),
		);
		expect(values[2]![1]).toBe('Inh');
	});
	it('takes a cell typed in the ShapeSheet window to a lookup of a master', async () => {
		const bytes = await drawing(box('1', line + related(1, '2')) + stencil('2', related(4, '1')));
		const [value, formula] = (
			await after(
				bytes,
				{ type: 'set-sheet-cell', pageId: '0', shapeId: '1', cell: 'LineWeight', formula: '4 pt' },
				'0',
				'2|LineWeight',
			)
		)[0]!;
		expect(Number(value)).toBeCloseTo(4 / 72, 9);
		expect(formula).toBe('Inh');
	});
});

describe('members of a container that follow nothing', () => {
	const formatted = async (bytes: Uint8Array) =>
		Number((await after(bytes, weight(), '0', '1|LineWeight'))[0]![0]);
	it('may be more than can be worked out', async () => {
		const ids = Array.from({ length: 2_100 }, (_, index) => String(index + 10));
		const members = ids.map((id) => stencil(id, related(4, '1'), '6')).join('');
		expect(
			await formatted(await drawing(box('1', line + related(1, ...ids)) + members)),
		).toBeCloseTo(4 / 72, 9);
	});
	it.each([
		['lack a master', box('1', line + related(1, '2')) + stencil('2', related(4, '1'), '99')],
		[
			'hold a part without a master shape',
			box('1', line + related(1, '2')) + odd('2', related(4, '1'), '6'),
		],
		[
			'look up another container',
			box('1', line) + box('3', related(1, '4')) + odd('4', related(4, '3'), '4'),
		],
	])('may %s', async (_, shapes) =>
		expect(await formatted(await drawing(shapes))).toBeCloseTo(4 / 72, 9),
	);
	it('are refused when such a shape does look the format up', async () => {
		const bytes = await drawing(box('1', line + related(1, '4')) + odd('4', related(4, '1'), '4'));
		await expect(editVsdx(bytes, [weight()])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
		});
	});
});

describe('formulas on another page', () => {
	it.each([
		['1+DEPENDSON(Pages[Page 1]!Sheet.1!LineWeight)'],
		['SETATREF(Pages[Page 1]!Sheet.1!LineWeight)'],
		['UNKNOWNFN(LineWeight)'],
	])('still refuse a format for %s', async (formula) => {
		const bytes = await drawing(box('1', line), box('1') + box('2', user('P', 1, formula)));
		await expect(editVsdx(bytes, [weight()])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
		});
	});
	it('let a shape be resized when they look a width up there', async () => {
		const bytes = await drawing(
			box('1'),
			box('1', related(1, '2')) + stencil('2', related(4, '1'), '8'),
		);
		const resize: VisioEdit = {
			type: 'resize-shape',
			pageId: '0',
			shapeId: '1',
			width: 4,
			height: 1,
		};
		expect(await after(bytes, resize, '0', '1|Width')).toEqual([['4']]);
	});
});

describe('edits that work out no shape inside the edited container', () => {
	const actions = section(
		'Actions',
		`<Row N="Go">${cell('Action', 0, 'SETF(GetRef(User.T),2)')}${cell('Menu', 'Go')}</Row>`,
	);
	const acting = (master: string, menu = actions) =>
		drawing(
			box('1', related(1, '2') + user('T', 1) + menu) + stencil('2', related(4, '1'), master),
		);
	const run: VisioEdit = { type: 'run-action', pageId: '0', shapeId: '1', row: 'Go' };
	const target = { pageId: '0', shapeId: '1' };
	it.each<[string, () => Promise<Uint8Array>, VisioEdit]>([
		['a shape action', () => acting('4'), run],
		[
			'a control handle',
			() =>
				drawing(
					box(
						'1',
						related(1, '2') +
							user('T', 0.5, 'Controls.Row_1') +
							section('Control', `<Row N="Row_1">${cell('X', 0.5)}${cell('Y', 0.5)}</Row>`),
					) + stencil('2', related(4, '1')),
				),
			{ type: 'set-control', ...target, row: 'Row_1', x: 1 },
		],
		[
			'a behavior',
			() =>
				drawing(
					box('1', related(1, '2')) +
						box('2', related(4, '1') + user('B', 0, 'CONTAINERSHEETREF(1)!NoAlignBox')),
				),
			{ type: 'set-shape-behavior', ...target, behavior: { noAlignBox: 1 } },
		],
		[
			'a deleted row',
			() => acting('4', ''),
			{ type: 'delete-sheet-row', ...target, cell: 'User.T' },
		],
		[
			'a resize that a member takes its height from',
			() => drawing(stencil('1', related(1, '2'), '6') + stencil('2', related(4, '1'), '8')),
			{ type: 'resize-shape', ...target, width: 4, height: 1 },
		],
	])('refuse %s that a member looks up', async (_, bytes, edit) => {
		await expect(editVsdx(await bytes(), [edit])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
			message: expect.stringMatching(/^(Another shape computes|A container or a shape in one)/),
		});
	});
	it('run an action that no member looks up', async () => {
		expect(await after(await acting('6'), run, '0', '1|User:0|T|Value')).toEqual([['2']]);
	});
});

describe('a shape that reads every link of a chain', () => {
	it('is worked out after each of them, which is no circle', async () => {
		const ids = Array.from({ length: 30 }, (_, index) => index + 1);
		const links = ids.map((id) =>
			box(String(id), cell('LineWeight', 0.01, id > 1 ? `Sheet.${id - 1}!LineWeight` : '')),
		);
		const sum = ids.map((id) => `Sheet.${id}!LineWeight`).join('+');
		const bytes = await drawing(links.join('') + box('99', user('Sum', 0.3, sum)));
		const [value] = (await after(bytes, weight(), '0', '99|User:0|Sum|Value'))[0]!;
		expect(Number(value)).toBeCloseTo((30 * 4) / 72, 9);
	});
});

describe('lines glued inside a shape that follows', () => {
	const point = section(
		'Connection',
		`<Row IX="0">${cell('X', 2, 'Width*1')}${cell('Y', 0.5)}</Row>`,
	);
	const glued = (name: string, axis: string) =>
		cell(name, 2, `PAR(PNT(Sheet.${axis}!Connections.X1,Sheet.${axis}!Connections.Y1))`);
	const frame = cell('PinX', 2) + cell('PinY', 2) + cell('Width', 4) + cell('Height', 4);
	const part = (id: string, extra: string, attributes: string) =>
		shape(id, cell('PinX', 1) + cell('PinY', 1) + extra + point + rectangle, attributes);
	const ends = cell('BeginX', 0) + cell('BeginY', 0);
	const group = (width: string, pin: string) =>
		fixture({
			pages: [
				{
					id: '0',
					contents:
						`<Shapes>${box('1')}${shape(
							'2',
							`${cell('PinX', 4, pin)}${cell('PinY', 5)}<Shapes>${part('3', width, 'Type="Shape" MasterShape="6"')}${shape('4', ends + glued('EndX', '3') + glued('EndY', '3'), 'Type="Shape" MasterShape="7"')}</Shapes>`,
							'Type="Group" Master="4"',
						)}</Shapes>` +
						'<Connects><Connect FromSheet="4" FromCell="EndX" FromPart="12" ToSheet="3" ToCell="Connections.X1" ToPart="100"/></Connects>',
				},
			],
			masters: [
				{
					id: '4',
					shapes: shape(
						'5',
						`${frame}<Shapes>${part('6', size, 'Type="Shape"')}${shape('7', ends + glued('EndX', '6') + glued('EndY', '6') + size, 'Type="Shape"')}</Shapes>`,
						'Type="Group"',
					),
				},
			],
		});
	const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 2 };
	it('go with it when it moves', async () => {
		const bytes = await group('', 'Sheet.1!PinX*2');
		expect(await after(bytes, move, '0', '2|PinX', '4|BeginX')).toEqual([
			['6', 'Sheet.1!PinX*2'],
			['0'],
		]);
	});
	it('refuse the edit when the part they are glued to changes its size', async () => {
		const bytes = await group(cell('Width', 2, 'Sheet.1!PinX*1'), '');
		await expect(editVsdx(bytes, [move])).rejects.toMatchObject({
			code: expect.stringMatching(/^(EDIT_|UNSUPPORTED_)/),
		});
	});
});
