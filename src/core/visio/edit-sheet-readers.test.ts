import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { cell, fixture, section, shape } from './test-fixtures';

const len = (name: string, value: number, formula = '') =>
	`<Cell N="${name}" V="${value}" U="DL"${formula ? ` F="${formula}"` : ''}/>`;
const reader = (formula: string) =>
	section('User', `<Row N="W"><Cell N="Value" V="3" U="DL" F="${formula}"/></Row>`);
const part = async (bytes: Uint8Array, name: string) =>
	(await (await JSZip.loadAsync(bytes)).file(name)!.async('string')) as string;
const outcome = async (bytes: Uint8Array, edit: VisioEdit) =>
	editVsdx(bytes, [edit]).then(
		(saved) => ({ saved }),
		(error: { code?: string }) => ({ code: error.code }),
	);

const shapeData = (extra = '') =>
	cell('PinX', 2) +
	cell('PinY', 2) +
	cell('Width', 3) +
	cell('Height', 1) +
	section(
		'Property',
		`<Row N="Cost">${cell('Value', 5)}${cell('Label', 'Cost')}${cell('Type', 2)}</Row>`,
	) +
	extra;
const dataSource = (formula: string, document = '') =>
	fixture({
		document,
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', shapeData())}</Shapes>`,
				pageCells: reader(formula),
			},
		],
	});
const setCost: VisioEdit = {
	type: 'set-shape-data',
	pageId: '0',
	shapeId: '1',
	row: 'Cost',
	data: { label: 'Cost', prompt: '', type: 'number', format: '', value: '9' },
};

describe('a Shape Data row read from a page or document sheet', () => {
	it('is refused for a page sheet reader, as for a page reader', async () => {
		const result = await outcome(await dataSource('Sheet.1!Prop.Cost*1'), setCost);
		expect(result).toMatchObject({ code: 'UNSUPPORTED_SHAPE_DATA_EDIT' });
	});
	it('is refused for a document sheet reader', async () => {
		const document = `<DocumentSheet>${section('User', `<Row N="X"><Cell N="Value" V="3" U="DL" F="Pages[Page 1]!Sheet.1!Prop.Cost*1"/></Row>`)}</DocumentSheet>`;
		const bytes = await fixture({
			document,
			pages: [{ id: '0', contents: `<Shapes>${shape('1', shapeData())}</Shapes>` }],
		});
		expect(await outcome(bytes, setCost)).toMatchObject({ code: 'UNSUPPORTED_SHAPE_DATA_EDIT' });
	});
	it('does not refuse a sheet formula that reads another row', async () => {
		const result = await outcome(await dataSource('Sheet.1!Width*1'), setCost);
		expect('saved' in result).toBe(true);
	});
});

const controlShape = (extra = '') =>
	shape(
		'1',
		cell('PinX', 2) +
			cell('PinY', 2) +
			len('Width', 2) +
			len('Height', 1) +
			len('LocPinX', 1, 'Width*0.5') +
			len('LocPinY', 0.5, 'Height*0.5') +
			`<Section N="Control"><Row N="Row_1">${len('X', 0.2)}${len('Y', 1)}${cell('XCon', 0)}${cell('YCon', 1)}${cell('CanGlue', 0)}</Row></Section>` +
			extra,
	);
const drag: VisioEdit = {
	type: 'set-control',
	pageId: '0',
	shapeId: '1',
	row: 'Row_1',
	x: 0.5,
};
const document = (formula: string) =>
	`<DocumentSheet>${section('User', `<Row N="X"><Cell N="Value" V="3" U="DL" F="${formula}"/></Row>`)}</DocumentSheet>`;

describe('a control handle read from a page or document sheet', () => {
	const build = (pageFormula = '', documentFormula = '') =>
		fixture({
			document: documentFormula ? document(documentFormula) : '',
			pages: [
				{
					id: '0',
					contents: `<Shapes>${controlShape()}</Shapes>`,
					...(pageFormula ? { pageCells: reader(pageFormula) } : {}),
				},
			],
		});
	it('is refused for a page sheet reader', async () => {
		expect(await outcome(await build('Sheet.1!Controls.Row_1*1'), drag)).toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
	it('is refused for a document sheet reader', async () => {
		expect(
			await outcome(await build('', 'Pages[Page 1]!Sheet.1!Controls.Row_1*1'), drag),
		).toMatchObject({ code: 'EDIT_UNSUPPORTED_DEPENDENCY' });
	});
	it('still saves when the sheets read something else', async () => {
		const result = await outcome(await build('Sheet.1!Width*1'), drag);
		expect('saved' in result).toBe(true);
	});
});

const actionMaster = shape(
	'6',
	cell('PinX', 2) +
		cell('PinY', 2) +
		cell('Width', 2) +
		cell('Height', 1) +
		cell('LocPinX', 1, 'Width*0.5') +
		cell('LocPinY', 0.5, 'Height*0.5') +
		`<Section N="Actions"><Row N="Row_1">${cell('Menu', 'Show', 'IF(Geometry2.NoShow=1,&quot;Show&quot;,&quot;Hide&quot;)')}${cell('Action', 0, 'SETF(GetRef(Geometry2.NoShow),NOT(Geometry2.NoShow))')}${cell('Checked', 0)}${cell('Disabled', 0)}</Row></Section>` +
		`<Section N="Geometry" IX="0">${cell('NoFill', 0)}</Section>` +
		`<Section N="Geometry" IX="1">${cell('NoFill', 1)}${cell('NoShow', 1)}</Section>`,
	'Type="Shape"',
);
describe('an action target read from a page sheet', () => {
	const build = (formula: string) =>
		fixture({
			masters: [{ id: '2', shapes: actionMaster }],
			pages: [
				{
					id: '0',
					contents: `<Shapes><Shape ID="1" Type="Shape" Master="2">${cell('PinX', 2)}${cell('PinY', 6)}</Shape></Shapes>`,
					pageCells: reader(formula),
				},
			],
		});
	const run: VisioEdit = { type: 'run-action', pageId: '0', shapeId: '1', row: 'Row_1' };
	it('is refused when a sheet formula reads the cell the action sets', async () => {
		expect(await outcome(await build('Sheet.1!Geometry2.NoShow*1'), run)).toMatchObject({
			code: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
	it('runs when the sheet reads something else, leaving pages.xml alone', async () => {
		const source = await build('Sheet.1!Width*1');
		const result = await outcome(source, run);
		if (!('saved' in result)) throw new Error(String(result.code));
		expect(await part(result.saved.bytes, 'visio/pages/pages.xml')).toBe(
			await part(source, 'visio/pages/pages.xml'),
		);
	});
});

const box = (extra = '') =>
	cell('PinX', 2) +
	cell('PinY', 2) +
	len('Width', 2) +
	len('Height', 1) +
	len('LocPinX', 1, 'Width*0.5') +
	len('LocPinY', 0.5, 'Height*0.5') +
	extra;
const stencil = shape('6', box(), 'Type="Shape"');
const instanceOf = (id = '1') =>
	`<Shape ID="${id}" Type="Shape" Master="2">${cell('PinX', 2)}${cell('PinY', 6)}</Shape>`;

describe('a stencil shape resized under a page sheet reader', () => {
	const resizeInstance: VisioEdit = {
		type: 'resize-shape',
		pageId: '0',
		shapeId: '1',
		width: 4,
		height: 2,
	};
	for (const formula of ['Sheet.1!Width*1', 'Sheet.1!Height*1'])
		it(`refuses ${formula}`, async () => {
			const bytes = await fixture({
				masters: [{ id: '2', shapes: stencil }],
				pages: [
					{ id: '0', contents: `<Shapes>${instanceOf()}</Shapes>`, pageCells: reader(formula) },
				],
			});
			const result = await outcome(bytes, resizeInstance);
			expect(result).toMatchObject({ code: 'EDIT_UNSUPPORTED_DEPENDENCY' });
		});
	it('refuses a member of a resized group', async () => {
		const group = shape(
			'9',
			len('Width', 4) +
				len('Height', 3) +
				cell('PinX', 5) +
				cell('PinY', 6) +
				len('LocPinX', 1, 'Width*0.25') +
				len('LocPinY', 0.75, 'Height*0.25') +
				cell('Angle', 0) +
				`<Shapes>${instanceOf()}</Shapes>`,
			'Type="Group"',
		);
		const bytes = await fixture({
			masters: [{ id: '2', shapes: stencil }],
			pages: [
				{ id: '0', contents: `<Shapes>${group}</Shapes>`, pageCells: reader('Sheet.1!Width*1') },
			],
		});
		const result = await outcome(bytes, {
			type: 'resize-shape',
			pageId: '0',
			shapeId: '9',
			width: 8,
			height: 6,
			anchor: { x: 0, y: 0 },
		});
		expect(result).toMatchObject({ code: 'EDIT_UNSUPPORTED_DEPENDENCY' });
	});
});

describe('readers on other pages', () => {
	const read = (cellName: string) => `Pages[Page 1]!Sheet.1!${cellName}*1`;
	const shapeReader = shape('1', len('Width', 2, read('Width')));
	const twoPages = (first: string, second: { contents?: string; pageCells?: string }) =>
		fixture({
			masters: [
				{ id: '2', shapes: stencil },
				{ id: '3', shapes: actionMaster },
			],
			pages: [
				{ id: '0', contents: `<Shapes>${first}</Shapes>` },
				{
					id: '1',
					contents: `<Shapes>${second.contents ?? shape('1', len('Width', 1))}</Shapes>`,
					...(second.pageCells ? { pageCells: second.pageCells } : {}),
				},
			],
		});
	const resizeInstance: VisioEdit = {
		type: 'resize-shape',
		pageId: '0',
		shapeId: '1',
		width: 4,
		height: 2,
	};
	const refused = { code: 'EDIT_UNSUPPORTED_DEPENDENCY' };
	it('refuses a stencil resize that a shape on another page reads', async () => {
		const bytes = await twoPages(instanceOf(), { contents: shapeReader });
		expect(await outcome(bytes, resizeInstance)).toMatchObject(refused);
	});
	it('refuses a stencil resize that a page sheet on another page reads', async () => {
		const bytes = await twoPages(instanceOf(), { pageCells: reader(read('Width')) });
		expect(await outcome(bytes, resizeInstance)).toMatchObject(refused);
	});
	it('refuses a stencil resize that a document sheet formula reads', async () => {
		const bytes = await fixture({
			document: document(read('Width')),
			masters: [{ id: '2', shapes: stencil }],
			pages: [{ id: '0', contents: `<Shapes>${instanceOf()}</Shapes>` }],
		});
		expect(await outcome(bytes, resizeInstance)).toMatchObject(refused);
	});
	it('does not refuse when the other page reads another page or another cell', async () => {
		const other = await twoPages(instanceOf(), {
			pageCells: reader('Pages[Page 2]!Sheet.1!Width*1'),
		});
		expect('saved' in (await outcome(other, resizeInstance))).toBe(true);
		const cellOnly = await twoPages(instanceOf(), { pageCells: reader(read('PinX')) });
		expect('saved' in (await outcome(cellOnly, resizeInstance))).toBe(true);
	});
	it('refuses a stencil resize when a computed read may name the shape', async () => {
		const computed = 'INDIRECT(&quot;Pages[Page 1]!Sheet.1!&quot;&amp;&quot;Width&quot;)';
		const bytes = await twoPages(instanceOf(), {
			contents: shape('1', len('Width', 2, computed)),
		});
		expect(await outcome(bytes, resizeInstance)).toMatchObject(refused);
		const other = computed.replace('Sheet.1!', 'Sheet.7!');
		const unrelated = await twoPages(instanceOf(), {
			contents: shape('1', len('Width', 2, other)),
		});
		expect('saved' in (await outcome(unrelated, resizeInstance))).toBe(true);
	});
	it('refuses a control drag that another page reads', async () => {
		const bytes = await twoPages(controlShape(), { pageCells: reader(read('Controls.Row_1')) });
		expect(await outcome(bytes, drag)).toMatchObject(refused);
	});
	it('refuses an action that another page reads', async () => {
		const bytes = await twoPages(
			`<Shape ID="1" Type="Shape" Master="3">${cell('PinX', 2)}${cell('PinY', 6)}</Shape>`,
			{
				pageCells: reader(read('Geometry2.NoShow')),
			},
		);
		expect(
			await outcome(bytes, { type: 'run-action', pageId: '0', shapeId: '1', row: 'Row_1' }),
		).toMatchObject(refused);
	});
	it('refuses a group resize that another page reads', async () => {
		const group = shape(
			'9',
			len('Width', 4) +
				len('Height', 3) +
				cell('PinX', 5) +
				cell('PinY', 6) +
				len('LocPinX', 1, 'Width*0.25') +
				len('LocPinY', 0.75, 'Height*0.25') +
				cell('Angle', 0) +
				`<Shapes>${instanceOf()}</Shapes>`,
			'Type="Group"',
		);
		const bytes = await twoPages(group, { pageCells: reader(read('Width')) });
		expect(
			await outcome(bytes, {
				type: 'resize-shape',
				pageId: '0',
				shapeId: '9',
				width: 8,
				height: 6,
				anchor: { x: 0, y: 0 },
			}),
		).toMatchObject(refused);
	});
});
