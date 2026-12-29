import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { snapshotShapeDesignEdit } from './edit-shape-design';
import { parseVsdx } from './parser';
import { fixture, shape } from './test-fixtures';

const c = (name: string, value: string | number, formula = '') =>
	`<Cell N="${name}" V="${value}"${formula ? ` F="${formula}"` : ''}/>`;
const box =
	c('PinX', 2) +
	c('PinY', 2) +
	c('Width', 2) +
	c('Height', 1) +
	c('LocPinX', 1, 'Width*0.5') +
	c('LocPinY', 0.5, 'Height*0.5');
/** A plain shape, a stencil shape whose menu shows a lock, and a group with a formula lock. */
const source = () =>
	fixture({
		masters: [
			{
				id: '2',
				shapes: shape(
					'6',
					`${box}${c('LockHeight', 1, 'GUARD(1)')}${c('LockRotate', 1)}<Section N="Actions"><Row N="Row_1">${c('Menu', 'Lock')}${c('Checked', 0, 'LockTextEdit')}</Row></Section>`,
					'Type="Shape"',
				),
			},
		],
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', box, 'Name="Pump" NameU="Pump"')}<Shape ID="3" Type="Shape" Master="2" NameU="Valve" Name="Valve">${c('PinX', 5)}</Shape><Shape ID="4" Type="Group">${box}<Shapes>${shape('5', box + c('LockFormat', 1, 'Sheet.4!LockFormat'))}</Shapes></Shape></Shapes>`,
			},
		],
	});
const protect = (shapeId: string, locks: Record<string, boolean>): VisioEdit => ({
	type: 'set-shape-protection',
	pageId: '0',
	shapeId,
	locks,
});
const rename = (shapeId: string, name: string): VisioEdit => ({
	type: 'set-shape-name',
	pageId: '0',
	shapeId,
	name,
});
const shapes = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!.shapes;
const page = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
const refusal = async (edit: VisioEdit, bytes?: Uint8Array) =>
	editVsdx(bytes ?? (await source()), [edit]).then(
		() => undefined,
		(error: { code?: string }) => error.code,
	);

describe('formatting a group with a protected member', () => {
	it('is no refusal when the other members already have it', async () => {
		const members =
			shape('6', box) + shape('7', box + c('FillForegnd', '#00ff00', 'GUARD(RGB(0,255,0))'));
		const bytes = await fixture({
			masters: [
				{ id: '2', shapes: shape('5', `${box}<Shapes>${members}</Shapes>`, 'Type="Group"') },
			],
			pages: [
				{
					id: '0',
					contents: `<Shapes><Shape ID="1" Type="Group" Master="2">${c('PinX', 5)}<Shapes><Shape ID="2" Type="Shape" MasterShape="6"/><Shape ID="3" Type="Shape" MasterShape="7"/></Shapes></Shape></Shapes>`,
				},
			],
		});
		const red: VisioEdit = {
			type: 'format-shape',
			pageId: '0',
			shapeId: '1',
			fillColor: '#ff0000',
		};
		const { bytes: first } = await editVsdx(bytes, [red]);
		expect((await page(first)).toLowerCase()).toContain('#ff0000');
		expect(await refusal(red, first)).toBeUndefined();
	});
});

describe('a new section of a shape with Data texts', () => {
	it('is written before them, as Visio orders a shape', async () => {
		const bytes = await fixture({
			pages: [{ id: '0', contents: `<Shapes>${shape('1', `${box}<Text>Pump</Text>`)}</Shapes>` }],
		});
		const { bytes: named } = await editVsdx(bytes, [
			{ type: 'set-shape-special', pageId: '0', shapeId: '1', data1: 'x' } as VisioEdit,
		]);
		const { bytes: saved } = await editVsdx(named, [
			{ type: 'format-text', pageId: '0', shapeId: '1', bold: true },
		]);
		const xml = await page(saved);
		expect(xml).toContain('<Data1>x</Data1>');
		expect(xml.indexOf('<Section N="Character">')).toBeGreaterThan(0);
		expect(xml.indexOf('<Section N="Character">')).toBeLessThan(xml.indexOf('<Data1>'));
	});
});

describe('set-shape-protection', () => {
	it('sets and clears locks of several shapes in one edit, over the master', async () => {
		const saved = await editVsdx(await source(), [
			protect('1', { width: true, moveX: true, text: true }),
			protect('3', { rotate: false }),
		]);
		const [pump, valve] = await shapes(saved.bytes);
		expect(pump!.locks).toEqual({ width: true, moveX: true, text: true });
		expect(valve!.locks).toEqual({ height: true });
		const cleared = await editVsdx(saved.bytes, [
			protect('1', { width: false, moveX: false, text: false }),
		]);
		expect((await shapes(cleared.bytes))[0]!.locks).toBeUndefined();
	});

	it('recalculates what reads the lock and reaches a shape in a group', async () => {
		const saved = await editVsdx(await source(), [
			protect('3', { text: true }),
			protect('5', { select: true }),
		]);
		expect(await page(saved.bytes)).toContain('<Cell N="Checked" V="1" F="Inh"/>');
		expect((await shapes(saved.bytes))[2]!.children[0]!.locks).toEqual({
			format: true,
			select: true,
		});
	});

	it('writes nothing for a lock that is already so, guarded or not', async () => {
		const saved = await editVsdx(await source(), [
			protect('3', { height: true }),
			protect('1', { width: false }),
		]);
		expect(saved.changedParts).toEqual([]);
	});

	it('refuses guarded locks, formula locks and unknown names', async () => {
		expect(await refusal(protect('3', { height: false }))).toBe('EDIT_PROTECTED_CELL');
		expect(await refusal(protect('5', { format: false }))).toBe('EDIT_PROTECTED_CELL');
		expect(await refusal(protect('1', { constructor: true }))).toBe('INVALID_EDIT');
		expect(await refusal(protect('99', { text: true }))).toBe('EDIT_TARGET_NOT_FOUND');
	});
});

describe('set-shape-name', () => {
	it('renames as Visio saves it: the universal name follows until it is custom', async () => {
		const once = await editVsdx(await source(), [rename('1', ' Main pump ')]);
		expect((await shapes(once.bytes))[0]).toMatchObject({ name: 'Main pump', nameU: 'Main pump' });
		const twice = await editVsdx(once.bytes, [rename('1', 'Other')]);
		expect((await shapes(twice.bytes))[0]).toMatchObject({ name: 'Other', nameU: 'Main pump' });
		expect(await page(twice.bytes)).toContain('IsCustomNameU="1"');
	});

	it('names a shape nobody named, also inside a group', async () => {
		const saved = await editVsdx(await source(), [rename('4', 'Skid'), rename('5', 'Motor')]);
		const group = (await shapes(saved.bytes))[2]!;
		expect([group.name, group.children[0]!.name]).toEqual(['Skid', 'Motor']);
		expect((await editVsdx(await source(), [rename('4', 'Sheet.4')])).changedParts).toEqual([]);
	});

	it('refuses the names Visio does not take and one that is taken', async () => {
		expect(await refusal(rename('1', 'valve'))).toBe('EDIT_DUPLICATE_SHAPE_NAME');
		for (const name of ['', '{a}', 'x'.repeat(32), 'a\nb', 'Sheet.3'])
			expect(await refusal(rename('1', name)), name).toMatch(/^INVALID_EDIT/);
		expect(() =>
			snapshotShapeDesignEdit({ type: 'set-shape-name', pageId: '0', shapeId: '5:x', name: 'a' }),
		).toThrow();
	});

	it('refuses while a link names the shape', async () => {
		const linked = await editVsdx(await source(), [
			{
				type: 'set-shape-hyperlink',
				pageId: '0',
				shapeId: '4',
				hyperlink: { address: '', subAddress: 'Page-1/Pump', description: '' },
			},
		]);
		expect(await refusal(rename('1', 'New'), linked.bytes)).toBe('EDIT_UNSUPPORTED_DEPENDENCY');
		expect(await refusal(rename('4', 'New'), linked.bytes)).toBeUndefined();
	});
});

describe('set-shape-special', () => {
	const special = (shapeId: string, texts: object) =>
		({ type: 'set-shape-special', pageId: '0', shapeId, ...texts }) as VisioEdit;
	const withMaster = () =>
		fixture({
			masters: [
				{
					id: '2',
					shapes: shape(
						'6',
						`${box}${c('HelpTopic', 'help.chm!#5')}<Data1>from master</Data1><Text>T</Text>`,
						'Type="Shape"',
					),
				},
			],
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', `${box}<Text>Pump</Text>`)}<Shape ID="3" Type="Shape" Master="2">${c('PinX', 5)}</Shape><Shape ID="4" Type="Shape">${box}<Section N="Field"><Row IX="0">${c('Value', 'x', 'DATA2()')}</Row></Section></Shape></Shapes>`,
				},
			],
		});

	it('stores the texts where Visio 16 does and reads them back', async () => {
		const texts = {
			data1: 'one & <a>',
			data2: 'two\nlines',
			data3: 'three',
			help: 'help.chm!#5',
			copyright: '(c) me',
		};
		const first = await editVsdx(await withMaster(), [special('1', { data3: 'three' })]);
		const saved = await editVsdx(first.bytes, [special('1', texts)]);
		expect(await page(saved.bytes)).toMatch(
			/<Cell N="HelpTopic" V="help\.chm!#5"\/><Cell N="Copyright" V="\(c\) me"\/><Data1>one &amp; &lt;a&gt;<\/Data1><Data2>two\nlines<\/Data2><Data3>three<\/Data3><Text>/,
		);
		expect((await shapes(saved.bytes))[0]!.special).toEqual(texts);
		expect((await editVsdx(saved.bytes, [special('1', texts)])).changedParts).toEqual([]);
		const cleared = await editVsdx(saved.bytes, [
			special('1', { data1: '', data2: '', data3: '', help: '' }),
		]);
		expect(await page(cleared.bytes)).not.toContain('<Data');
		expect((await shapes(cleared.bytes))[0]!.special).toEqual({ copyright: '(c) me' });
	});

	it('puts its own texts over those of the master, which show again when emptied', async () => {
		const saved = await editVsdx(await withMaster(), [special('3', { data1: 'own', help: '' })]);
		expect((await shapes(saved.bytes))[1]!.special).toEqual({ data1: 'own' });
		const emptied = await editVsdx(saved.bytes, [special('3', { data1: '' })]);
		expect((await shapes(emptied.bytes))[1]!.special).toEqual({ data1: 'from master' });
	});

	it('refuses a second copyright, a text a field shows and texts that cannot be stored', async () => {
		const saved = (await editVsdx(await withMaster(), [special('1', { copyright: 'A' })])).bytes;
		expect(await refusal(special('1', { copyright: 'B' }), saved)).toBe('EDIT_PROTECTED_CELL');
		expect(await refusal(special('4', { data2: 'new' }), saved)).toBe(
			'EDIT_UNSUPPORTED_DEPENDENCY',
		);
		expect(await refusal(special('4', { data1: 'new' }), saved)).toBeUndefined();
		for (const bad of [{}, { data1: 5 }, { data1: 'x'.repeat(5000) }, { help: 'a\nb' }])
			expect(() => snapshotShapeDesignEdit(special('1', bad) as never)).toThrow();
	});
});

describe('set-shape-behavior', () => {
	const behave = (shapeId: string, behavior: Record<string, number>): VisioEdit => ({
		type: 'set-shape-behavior',
		pageId: '0',
		shapeId,
		behavior,
	});
	const own = async (bytes: Uint8Array, id: string) => {
		const xml = await page(bytes);
		const start = xml.indexOf(`<Shape ID="${id}"`);
		const sheet = xml.slice(start, xml.slice(start + 1).search(/<(?:Shapes|\/Shape)>/) + start + 1);
		return Object.fromEntries(
			[...sheet.matchAll(/<Cell N="((?:No[A-Z]|NonP|Is[A-Z]|\w+Mode)\w*)" V="(\d)"\/>/g)].map(
				([, name, value]) => [name, value],
			),
		);
	};

	it('saves the cells and values Visio saves', async () => {
		const { bytes } = await editVsdx(await source(), [
			behave('1', {
				noObjHandles: 1,
				noCtlHandles: 1,
				noAlignBox: 1,
				nonPrinting: 1,
				isDropSource: 1,
				resizeMode: 1,
			}),
			behave('4', {
				selectMode: 0,
				displayMode: 1,
				isDropTarget: 1,
				isSnapTarget: 0,
				isTextEditTarget: 0,
				resizeMode: 2,
			}),
			behave('3', { noAlignBox: 1 }),
		]);
		expect(await own(bytes, '1')).toEqual({
			NoObjHandles: '1',
			NoCtlHandles: '1',
			NoAlignBox: '1',
			NonPrinting: '1',
			IsDropSource: '1',
			ResizeMode: '1',
		});
		expect(await own(bytes, '4')).toEqual({
			SelectMode: '0',
			DisplayMode: '1',
			IsDropTarget: '1',
			IsSnapTarget: '0',
			IsTextEditTarget: '0',
			ResizeMode: '2',
		});
		expect(await own(bytes, '3')).toEqual({ NoAlignBox: '1' });
		const [pump, , group] = await shapes(bytes);
		expect(pump!.visibility?.nonPrinting).toBe(true);
		expect(group!.groupDisplayMode).toBe(1);
		// What a shape has already, or has by default, is not written.
		const again = await editVsdx(bytes, [
			behave('4', { selectMode: 0 }),
			behave('1', { noObjHandles: 1 }),
		]);
		expect(again.changedParts).toEqual([]);
		const plain = await editVsdx(await source(), [
			behave('4', { selectMode: 1, displayMode: 2, isSnapTarget: 1 }),
		]);
		expect(plain.changedParts).toEqual([]);
	});

	it('refuses what is no setting, a group setting of a shape, and a guarded cell', async () => {
		expect(await refusal(behave('1', { selectMode: 0 }))).toBe('EDIT_TARGET_NOT_FOUND');
		expect(await refusal(behave('1', { resizeMode: 3 }))).toBe('INVALID_EDIT');
		expect(await refusal(behave('1', { nonPrinting: 0.5 }))).toBe('INVALID_EDIT');
		expect(await refusal(behave('1', { constructor: 1 }))).toBe('INVALID_EDIT');
		const guarded = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', box + c('NonPrinting', 0, 'GUARD(0)'))}</Shapes>`,
				},
			],
		});
		expect(await refusal(behave('1', { nonPrinting: 1 }), guarded)).toBe('EDIT_PROTECTED_CELL');
	});
});
