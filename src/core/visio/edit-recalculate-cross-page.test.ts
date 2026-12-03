import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';
import { VISIO_NS } from './sheet';
import { recalculateVisioCells } from './edit-recalculate';
import {
	createVisioRecalculationContext,
	setVisioRecalculationContext,
} from './edit-recalculate-context';
import { parseVisioFormula } from './formula';

const user = (name: string, value: number, formula = '') =>
	`<Row N="${name}">${cell('Value', value, formula)}</Row>`;
const size = (width: number, height: number) =>
	cell('PinX', 2) +
	cell('PinY', 2) +
	cell('Width', width) +
	cell('Height', height) +
	cell('LocPinX', width / 2, 'Width*0.5') +
	cell('LocPinY', height / 2, 'Height*0.5') +
	rectangle;
const document = `<DocumentSheet>${section('User', user('Base', 5))}</DocumentSheet>`;
const drawing = () =>
	fixture({
		document,
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', size(3, 1))}</Shapes>`,
				pageCells:
					cell('DrawingSizeType', 3) +
					cell('DrawingResizeType', 0) +
					cell('PageScale', 1) +
					cell('DrawingScale', 1),
			},
			{
				id: '1',
				contents: `<Shapes>${shape(
					'1',
					size(6, 1).replace(cell('Width', 6), cell('Width', 6, 'Pages[Page 1]!Sheet.1!Width*2')) +
						section(
							'User',
							user('Page', 8.5, 'ThePage!PageWidth') +
								user('Doc', 6, 'TheDoc!User.Base+1') +
								user('Named', 8.5, 'Pages[Page 1]!ThePage!PageWidth') +
								'<Row N="Chain"><Cell N="Value" V="12" U="DL" F="Width*2"/></Row>',
						),
				)}</Shapes>`,
			},
			{
				id: '2',
				contents: `<Shapes>${shape('1', size(1, 1).replace(cell('Width', 1), cell('Width', 1, 'Pages[Page 2]!Sheet.1!User.Chain/12')))}</Shapes>`,
			},
		],
	});
async function values(bytes: Uint8Array, part: string) {
	const doc = parseXml(await (await JSZip.loadAsync(bytes)).file(part)!.async('string'));
	const result = new Map<string, string>();
	for (const node of Array.from(doc.documentElement.getElementsByTagName('*')))
		if (node.hasAttribute('F')) result.set(node.getAttribute('F')!, node.getAttribute('V')!);
	return result;
}

describe('cross-page and document formulas follow an edit', () => {
	it('recalculates the cells of other pages that read an edited shape', async () => {
		const saved = await editVsdx(await drawing(), [
			{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 4, height: 1 },
		]);
		const second = await values(saved.bytes, 'visio/pages/page2.xml');
		expect(second.get('Pages[Page 1]!Sheet.1!Width*2')).toBe('8');
		// The same page's chain and a third page reading the second follow transitively.
		expect(second.get('Width*2')).toBe('16');
		expect(second.get('ThePage!PageWidth')).toBe('8.5');
		expect(second.get('TheDoc!User.Base+1')).toBe('6');
		expect(
			(await values(saved.bytes, 'visio/pages/page3.xml')).get(
				'Pages[Page 2]!Sheet.1!User.Chain/12',
			),
		).toBe('1.3333333333333333');
		expect(saved.changedParts).toContain('visio/pages/page2.xml');
	});
});

describe('page cells another page reads', () => {
	it('refuses a page resize that a Pages[...]!ThePage! reader depends on', async () => {
		await expect(
			editVsdx(await drawing(), [{ type: 'set-page-size', pageId: '0', width: 9, height: 11 }]),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY' });
	});
});

describe('qualified references', () => {
	it('parses page, document and shape qualifiers only on request', () => {
		const ast = (source: string) =>
			parseVisioFormula(source, { qualified: true }) as { kind: 'reference'; reference: unknown };
		expect(ast('Pages[Page-2]!Sheet.5!Width').reference).toEqual({
			page: 'Page-2',
			shapeId: '5',
			cell: 'Width',
		});
		expect(ast('Pages[A b]!ThePage!PageWidth').reference).toEqual({
			page: 'A b',
			sheet: 'page',
			cell: 'PageWidth',
		});
		expect(ast('Pages[A]!PageHeight').reference).toEqual({
			page: 'A',
			sheet: 'page',
			cell: 'PageHeight',
		});
		expect(ast('ThePage!PageWidth').reference).toEqual({ sheet: 'page', cell: 'PageWidth' });
		expect(ast('TheDoc!User.X').reference).toEqual({ sheet: 'doc', cell: 'User.X' });
		expect(() => parseVisioFormula('Pages[A]!Sheet.1!Width')).toThrow();
		expect(() => parseVisioFormula('TheDoc!User.X')).toThrow();
		expect(() => parseVisioFormula('Pages[A]!ThePage!PAGENAME()', { qualified: true })).toThrow();
	});
});

const page = (shapes: string) =>
	parseXml(`<PageContents xmlns="${VISIO_NS}"><Shapes>${shapes}</Shapes></PageContents>`)
		.documentElement;
const pagesPart = parseXml(
	`<Pages xmlns="${VISIO_NS}"><Page ID="0" Name="One" NameU="One"/><Page ID="1" Name="Two" NameU="Two"/></Pages>`,
).documentElement;
const widthOf = (root: Element) =>
	Array.from(root.getElementsByTagNameNS(VISIO_NS, 'Cell')).find(
		(node) => node.getAttribute('N') === 'Width',
	)!;

describe('cross-page dependency cycles', () => {
	const build = () => {
		const one = page(
			`<Shape ID="1">${cell('Width', 1, 'Pages[Two]!Sheet.1!Width+Height')}${cell('Height', 1)}</Shape>`,
		);
		const two = page(`<Shape ID="1">${cell('Width', 2, 'Pages[One]!Sheet.1!Width*2')}</Shape>`);
		const roots = new Map([
			['0', one],
			['1', two],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		return { one, two, roots };
	};
	const height = [{ pageId: '0', shapeId: '1', cell: 'Height' }];
	it('refuses a cycle across pages', () => {
		expect(() => recalculateVisioCells(build().roots, height)).toThrow(/cycle/i);
	});
	it('keeps the caches and reports a cycle when asked to', () => {
		const { one, two, roots } = build();
		const diagnostics: { code: string; message: string }[] = [];
		recalculateVisioCells(roots, height, { cycles: 'keep', diagnostics });
		expect(widthOf(one).getAttribute('V')).toBe('1');
		expect(widthOf(two).getAttribute('V')).toBe('2');
		expect(diagnostics.map((item) => item.code)).toContain('FORMULA_CYCLE');
	});
	it('reports a formula whose page cannot be resolved instead of leaving it silently stale', () => {
		const one = page(`<Shape ID="1">${cell('Width', 1)}</Shape>`);
		const two = page(`<Shape ID="1">${cell('Width', 2, 'Pages[Gone]!Sheet.1!Width*2')}</Shape>`);
		const roots = new Map([
			['0', one],
			['1', two],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		const diagnostics: { code: string; message: string }[] = [];
		recalculateVisioCells(roots, [{ pageId: '0', shapeId: '1', cell: 'Width' }], { diagnostics });
		expect(widthOf(two).getAttribute('V')).toBe('2');
		expect(diagnostics.map((item) => item.code)).toEqual(['FORMULA_STALE']);
	});
});
