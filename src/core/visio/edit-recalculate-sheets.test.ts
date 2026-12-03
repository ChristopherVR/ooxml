import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';
import { VISIO_NS } from './sheet';
import {
	createVisioRecalculationContext,
	longFormulaReads,
	setVisioRecalculationContext,
} from './edit-recalculate-context';
import { recalculateVisioCells } from './edit-recalculate';

const size = (width: number, formula = '') =>
	cell('PinX', 2) +
	cell('PinY', 2) +
	cell('Width', width, formula) +
	cell('Height', 1) +
	cell('LocPinX', width / 2, 'Width*0.5') +
	cell('LocPinY', 0.5, 'Height*0.5') +
	rectangle;
/** A User row holding a length, as Visio stores one: the unit is part of the cell. */
const length = (name: string, value: number, formula: string) =>
	`<Row N="${name}"><Cell N="Value" V="${value}" U="DL" F="${formula}"/></Row>`;
const pageSheet = (rows: string) => section('User', rows);
const documentSheet = (rows: string) => `<DocumentSheet>${section('User', rows)}</DocumentSheet>`;
const first = `<Shapes>${shape('1', size(3))}${shape('2', size(1))}</Shapes>`;
const reader = (formula: string) => `<Shapes>${shape('1', size(1, formula))}</Shapes>`;

async function text(bytes: Uint8Array, part: string) {
	return (await (await JSZip.loadAsync(bytes)).file(part)!.async('string')) as string;
}
async function valueOf(bytes: Uint8Array, part: string, formula: string) {
	const root = parseXml(await text(bytes, part)).documentElement;
	const node = Array.from(root.getElementsByTagName('*')).find(
		(item) => item.getAttribute('F') === formula,
	);
	return node?.getAttribute('V');
}
const widen = [{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 4, height: 1 }] as const;

describe('page and document sheet formulas are recalculated and saved', () => {
	it('recalculates a page sheet value and the cell that reads it', async () => {
		const source = await fixture({
			pages: [
				{ id: '0', contents: first, pageCells: pageSheet(length('W', 3, 'Sheet.1!Width')) },
				{ id: '1', contents: reader('Pages[Page 1]!ThePage!User.W*2') },
			],
		});
		const saved = await editVsdx(source, widen);
		expect(await valueOf(saved.bytes, 'visio/pages/pages.xml', 'Sheet.1!Width')).toBe('4');
		expect(
			await valueOf(saved.bytes, 'visio/pages/page2.xml', 'Pages[Page 1]!ThePage!User.W*2'),
		).toBe('8');
		expect(saved.changedParts).toContain('visio/pages/pages.xml');
		expect(saved.diagnostics.map((item) => item.code)).not.toContain('FORMULA_STALE');
	});

	it('recalculates a document sheet value read from another page', async () => {
		const source = await fixture({
			document: documentSheet(length('X', 3, 'Pages[Page 1]!Sheet.1!Width')),
			pages: [
				{ id: '0', contents: first },
				{ id: '1', contents: reader('TheDoc!User.X*2') },
			],
		});
		const saved = await editVsdx(source, widen);
		expect(await valueOf(saved.bytes, 'visio/document.xml', 'Pages[Page 1]!Sheet.1!Width')).toBe(
			'4',
		);
		expect(await valueOf(saved.bytes, 'visio/pages/page2.xml', 'TheDoc!User.X*2')).toBe('8');
		expect(saved.changedParts).toContain('visio/document.xml');
		expect(saved.changedParts).not.toContain('visio/pages/pages.xml');
	});

	it('follows a chain through a page sheet and the document sheet', async () => {
		const source = await fixture({
			document: documentSheet(length('X', 3, 'Pages[Page 1]!ThePage!User.W*3')),
			pages: [
				{ id: '0', contents: first, pageCells: pageSheet(length('W', 3, 'Sheet.1!Width')) },
				{ id: '1', contents: reader('TheDoc!User.X') },
			],
		});
		const saved = await editVsdx(source, widen);
		expect(await valueOf(saved.bytes, 'visio/pages/pages.xml', 'Sheet.1!Width')).toBe('4');
		expect(await valueOf(saved.bytes, 'visio/document.xml', 'Pages[Page 1]!ThePage!User.W*3')).toBe(
			'12',
		);
		expect(await valueOf(saved.bytes, 'visio/pages/page2.xml', 'TheDoc!User.X')).toBe('12');
	});

	it('refuses a cycle that runs through a sheet', async () => {
		const source = await fixture({
			document: documentSheet(length('B', 1, 'Pages[Page 1]!ThePage!User.A')),
			pages: [
				{
					id: '0',
					contents: first,
					pageCells: pageSheet(length('A', 1, 'TheDoc!User.B+Sheet.1!Width')),
				},
			],
		});
		await expect(editVsdx(source, widen)).rejects.toMatchObject({ code: 'EDIT_FORMULA_CYCLE' });
	});

	it('leaves the sheet parts byte-identical when an edit does not reach them', async () => {
		const source = await fixture({
			document: documentSheet(length('X', 3, 'Pages[Page 1]!Sheet.1!Width')),
			pages: [
				{ id: '0', contents: first, pageCells: pageSheet(length('W', 3, 'Sheet.1!Width')) },
				{ id: '1', contents: reader('TheDoc!User.X*2') },
			],
		});
		const saved = await editVsdx(source, [
			{ type: 'resize-shape', pageId: '0', shapeId: '2', width: 2, height: 1 },
		]);
		expect(saved.changedParts).not.toContain('visio/pages/pages.xml');
		expect(saved.changedParts).not.toContain('visio/document.xml');
		for (const part of ['visio/pages/pages.xml', 'visio/document.xml'])
			expect(await text(saved.bytes, part)).toBe(await text(source, part));
	});

	it('still refuses a sheet formula it cannot evaluate when the edit reaches it', async () => {
		const source = await fixture({
			pages: [
				{
					id: '0',
					contents: first,
					pageCells: pageSheet(length('W', 3, 'Sheet.1!Width+0*NOW()')),
				},
			],
		});
		await expect(editVsdx(source, widen)).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY',
		});
	});
});

const page = (shapes: string) =>
	parseXml(`<PageContents xmlns="${VISIO_NS}">${shapes}</PageContents>`).documentElement;
const pagesPart = parseXml(
	`<Pages xmlns="${VISIO_NS}"><Page ID="0" Name="One" NameU="One"/><Page ID="1" Name="Two" NameU="Two"/></Pages>`,
).documentElement;

describe('formulas too long to parse', () => {
	const long = `Pages[One]!Sheet.1!Width${'+0'.repeat(5000)}`;
	const edit = [{ pageId: '0', shapeId: '1', cell: 'Width' }];
	const build = () => {
		const roots = new Map([
			['0', page(`<Shapes>${shape('1', cell('Width', 1))}</Shapes>`)],
			['1', page(`<Shapes>${shape('1', cell('Width', 2, long))}</Shapes>`)],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		return roots;
	};
	it('joins the page that reads an edited page and reports its stale cache', () => {
		const diagnostics: { code: string; message: string }[] = [];
		const roots = build();
		recalculateVisioCells(roots, edit, { diagnostics });
		expect(diagnostics.map((item) => item.code)).toEqual(['FORMULA_STALE']);
		expect(diagnostics[0]!.message).toContain('page 1');
	});
	it('is refused when stale values are not tolerated', () => {
		expect(() => recalculateVisioCells(build(), edit, { follow: false })).toThrow();
	});
	it('names what it reads and the document', () => {
		const scan = { remaining: 1e6, memo: new Map() };
		const found = longFormulaReads(
			`TheDoc!User.X${' '.repeat(9000)}+Pages['A b']!Sheet.1!Width`,
			scan,
		);
		expect(found?.document).toBe(true);
		expect([...found!.pages]).toEqual(['a b']);
	});
	it('scans a formula once and stops at its budget', () => {
		const scan = { remaining: 20_000, memo: new Map() };
		const formula = `${'x'.repeat(9000)}Pages[One]!Sheet.1!Width`;
		longFormulaReads(formula, scan);
		longFormulaReads(formula, scan);
		expect(scan.remaining).toBeLessThan(20_000 - 9000);
		expect(scan.remaining).toBeGreaterThan(20_000 - 2 * formula.length);
		expect(() => longFormulaReads(`${'y'.repeat(12_000)}Pages[`, scan)).toThrow(/too long to scan/);
	});
});
