import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';
import { VISIO_NS } from './sheet';
import { recalculateVisioCells } from './edit-recalculate';
import {
	createVisioRecalculationContext,
	resolveVisioPage,
	setVisioRecalculationContext,
	visioRecalculationContext,
} from './edit-recalculate-context';
import { parseVisioFormula } from './formula';

const user = (name: string, value: number, formula = '') =>
	`<Row N="${name}">${cell('Value', value, formula)}</Row>`;
const lengthUser = (name: string, value: number, formula = '') =>
	`<Row N="${name}"><Cell N="Value" V="${value}" U="DL" F="${formula}"/></Row>`;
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
								lengthUser('Named', 8.5, 'Pages[Page 1]!ThePage!PageWidth') +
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
	it('refreshes a Pages[...]!ThePage! reader when that page is resized', async () => {
		const saved = await editVsdx(await drawing(), [
			{ type: 'set-page-size', pageId: '0', width: 9, height: 11 },
		]);
		const second = await values(saved.bytes, 'visio/pages/page2.xml');
		expect(second.get('Pages[Page 1]!ThePage!PageWidth')).toBe('9');
		// The second page's own width is unchanged, so its local reader keeps its cache.
		expect(second.get('ThePage!PageWidth')).toBe('8.5');
		expect(saved.changedParts).toEqual(['visio/pages/page2.xml', 'visio/pages/pages.xml']);
	});
	it('refuses a page resize whose reader cache has no length unit', async () => {
		const bytes = await JSZip.loadAsync(await drawing());
		const part = 'visio/pages/page2.xml';
		bytes.file(
			part,
			(await bytes.file(part)!.async('string')).replace(
				'<Cell N="Value" V="8.5" U="DL" F="Pages[Page 1]!ThePage!PageWidth"/>',
				'<Cell N="Value" V="8.5" F="Pages[Page 1]!ThePage!PageWidth"/>',
			),
		);
		await expect(
			editVsdx(await bytes.generateAsync({ type: 'uint8array' }), [
				{ type: 'set-page-size', pageId: '0', width: 9, height: 11 },
			]),
		).rejects.toMatchObject({ code: 'EDIT_FORMULA_UNIT' });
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
	it('does not report a formula of another page that names a page it cannot resolve', () => {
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
		expect(diagnostics).toEqual([]);
	});
});

const stored = (pageSheet: string) =>
	parseXml(
		`<Pages xmlns="${VISIO_NS}"><Page ID="0" Name="One" NameU="One"><PageSheet>${pageSheet}</PageSheet></Page><Page ID="1" Name="Two" NameU="Two"/></Pages>`,
	).documentElement;
const documentWith = (sheet: string) =>
	parseXml(
		`<VisioDocument xmlns="${VISIO_NS}"><DocumentSheet>${sheet}</DocumentSheet></VisioDocument>`,
	).documentElement;
const cellsNamed = (root: Element, name: string) =>
	Array.from(root.getElementsByTagNameNS(VISIO_NS, 'Cell')).filter(
		(node) => node.getAttribute('N') === name,
	);
const messages = (diagnostics: { message: string }[]) => diagnostics.map((item) => item.message);

describe('formulas on page and document sheets', () => {
	const pageSheetRoots = () => {
		const root = page(
			`<Shape ID="1">${cell('Width', 1)}</Shape><Shape ID="2">${cell('Width', 1, 'ThePage!User.W')}</Shape>`,
		);
		const roots = new Map([['0', root]]);
		setVisioRecalculationContext(
			roots,
			createVisioRecalculationContext(stored(section('User', lengthUser('W', 1, 'Sheet.1!Width')))),
		);
		return roots;
	};
	const edit = [{ pageId: '0', shapeId: '1', cell: 'Width' }];
	it('recalculates a page sheet cell an edit reaches, and what reads it', () => {
		const roots = pageSheetRoots();
		const context = visioRecalculationContext(roots)!;
		cellsNamed(roots.get('0')!, 'Width')[0]!.setAttribute('V', '7');
		const diagnostics: { code: string; message: string }[] = [];
		recalculateVisioCells(roots, edit, { diagnostics });
		expect(diagnostics).toEqual([]);
		expect(cellsNamed(context.pageSheets.get('0')!, 'Value')[0]!.getAttribute('V')).toBe('7');
		expect(cellsNamed(roots.get('0')!, 'Width')[1]!.getAttribute('V')).toBe('7');
		expect([...context.dirtySheets]).toEqual(['pages']);
	});
	it('refuses it when stale values are not tolerated', () => {
		expect(() => recalculateVisioCells(pageSheetRoots(), edit, { follow: false })).toThrow(
			/cannot be evaluated|page or document sheet/i,
		);
	});
	it('follows a document sheet formula that reads an edited page', () => {
		const one = page(`<Shape ID="1">${cell('Width', 1)}</Shape>`);
		const two = page(`<Shape ID="1">${cell('Width', 1, 'TheDoc!User.X')}</Shape>`);
		const roots = new Map([
			['0', one],
			['1', two],
		]);
		setVisioRecalculationContext(
			roots,
			createVisioRecalculationContext(
				pagesPart,
				documentWith(section('User', lengthUser('X', 1, 'Pages[One]!Sheet.1!Width'))),
			),
		);
		const diagnostics: { code: string; message: string }[] = [];
		cellsNamed(one, 'Width')[0]!.setAttribute('V', '4');
		recalculateVisioCells(roots, edit, { diagnostics });
		expect(diagnostics).toEqual([]);
		expect(cellsNamed(two, 'Width')[0]!.getAttribute('V')).toBe('4');
		expect(visioRecalculationContext(roots)!.dirtySheets.has('document')).toBe(true);
	});
});

describe('which pages an edit pulls in', () => {
	const unrelated = `<Shape ID="1">${cell('Width', 1)}${cell('Height', 1, 'Pages[Zed]!Sheet.1!Width')}<Foo F="NOW()"/></Shape>`;
	const edit = [{ pageId: '0', shapeId: '1', cell: 'Width' }];
	it('leaves out a page whose cross-page formulas cannot reach the edited page', () => {
		const roots = new Map([
			['0', page(`<Shape ID="1">${cell('Width', 1)}</Shape>`)],
			['1', page(unrelated)],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		expect(() => recalculateVisioCells(roots, edit)).not.toThrow();
	});
	it('treats a page that reads the edited page like an edited page', () => {
		const reader = `<Shape ID="1">${cell('Width', 1, 'Pages[One]!Sheet.1!Width*2')}<Foo F="NOW()"/></Shape>`;
		const roots = new Map([
			['0', page(`<Shape ID="1">${cell('Width', 1)}</Shape>`)],
			['1', page(reader)],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		expect(() => recalculateVisioCells(roots, edit)).toThrow(/unknown dependenc/i);
	});
	it('scans a hostile formula in linear time', () => {
		const one = page(`<Shape ID="1">${cell('Width', 1)}</Shape>`);
		const two = page(`<Shape ID="1">${cell('Width', 1, 'Pages['.repeat(60_000))}</Shape>`);
		const roots = new Map([
			['0', one],
			['1', two],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		const start = performance.now();
		recalculateVisioCells(roots, edit);
		expect(performance.now() - start).toBeLessThan(1000);
	});
});

describe('page names', () => {
	it('reads quoted names', () => {
		const ast = parseVisioFormula(`Pages['It''s']!Sheet.1!Width+Pages["A ]b"]!PageWidth`, {
			qualified: true,
		}) as { left: { reference: unknown }; right: { reference: unknown } };
		expect(ast.left.reference).toEqual({ page: "It's", shapeId: '1', cell: 'Width' });
		expect(ast.right.reference).toEqual({ page: 'A ]b', sheet: 'page', cell: 'PageWidth' });
	});
	it('resolves a quoted name to its page', () => {
		const one = page(`<Shape ID="1">${cell('Width', 1)}</Shape>`);
		const two = page(`<Shape ID="1">${cell('Width', 1, "Pages['One']!Sheet.1!Width*3")}</Shape>`);
		const roots = new Map([
			['0', one],
			['1', two],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		recalculateVisioCells(roots, [{ pageId: '0', shapeId: '1', cell: 'Width' }]);
		expect(widthOf(two).getAttribute('V')).toBe('3');
	});
	it('resolves by NameU before Name when the two collide across pages', () => {
		const names = parseXml(
			`<Pages xmlns="${VISIO_NS}"><Page ID="0" Name="Foo" NameU="X1"/><Page ID="1" Name="Y1" NameU="Foo"/></Pages>`,
		).documentElement;
		const context = createVisioRecalculationContext(names);
		expect(resolveVisioPage(context, 'foo')).toBe('1');
		expect(resolveVisioPage(context, 'x1')).toBe('0');
		expect(resolveVisioPage(context, 'y1')).toBe('1');
	});
	it('refuses a shape reference after a page or document sheet', () => {
		for (const source of [
			'ThePage!Sheet.3!Width',
			'TheDoc!Sheet.3!Width',
			'Pages[A]!ThePage!Sheet.3!Width',
		])
			expect(() => parseVisioFormula(source, { qualified: true })).toThrow();
	});
});

describe('unresolved references', () => {
	const unresolved = () => {
		const one = page(
			`<Shape ID="1">${cell('Width', 1)}${cell('Height', 1, 'Pages[Gone]!Sheet.1!Width')}</Shape>`,
		);
		const roots = new Map([['0', one]]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		return roots;
	};
	it('is reported once per transaction, not once per edit', () => {
		const diagnostics: { code: string; message: string }[] = [];
		const roots = unresolved();
		for (let i = 0; i < 3; i++)
			recalculateVisioCells(roots, [{ pageId: '0', shapeId: '1', cell: 'Width' }], { diagnostics });
		expect(diagnostics.filter((item) => item.code === 'FORMULA_STALE')).toHaveLength(1);
	});
});

describe('readers on pages that join the recalculation', () => {
	const edit = [{ pageId: '0', shapeId: '1', cell: 'Width' }];
	const withReader = (reader: string) => {
		const roots = new Map([
			['0', page(`<Shape ID="1">${cell('Width', 1)}</Shape>`)],
			['1', page(`<Shape ID="1">${reader}</Shape>`)],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		return roots;
	};
	/** The edit must not leave the stale cache unremarked: it is refused or reported. */
	const flagged = (reader: string) => {
		const diagnostics: { code: string; message: string }[] = [];
		const roots = withReader(reader);
		try {
			recalculateVisioCells(roots, edit, { diagnostics });
		} catch {
			return true;
		}
		return diagnostics.length > 0;
	};
	it('flags a dynamic reader of an edited page', () => {
		expect(
			flagged(
				cell('Width', 2, 'INDIRECT(&quot;Pages[One]!Sheet.&quot;&amp;&quot;1!Width&quot;)*2'),
			),
		).toBe(true);
	});
	it('flags a reader whose dependencies cannot be proven', () => {
		expect(flagged(cell('Width', 2, 'Pages[One]!Sheet.1!Width*2+0*Sheet.1!Foo!Bar'))).toBe(true);
		expect(flagged(cell('Width', 2, 'Pages[One]!ThePage!PAGENAME()'))).toBe(true);
	});
	it('flags formula markup outside the cells that reads an edited page', () => {
		expect(flagged(`${cell('Width', 2)}<Foo F="Pages[One]!Sheet.1!Width"/>`)).toBe(true);
	});
	it('flags a page sheet formula whose reads cannot be named', () => {
		const one = page(
			`<Shape ID="1">${cell('Width', 1)}</Shape><Shape ID="2">${cell('Width', 1, 'ThePage!User.W')}</Shape>`,
		);
		const roots = new Map([['0', one]]);
		setVisioRecalculationContext(
			roots,
			createVisioRecalculationContext(
				stored(
					section('User', user('W', 1, 'INDIRECT(&quot;Sheet.&quot;&amp;&quot;1!Width&quot;)')),
				),
			),
		);
		const diagnostics: { code: string; message: string }[] = [];
		recalculateVisioCells(roots, edit, { diagnostics });
		expect(messages(diagnostics).join()).toContain('User.W');
	});
	it('trims spaces inside the brackets of a quoted page name', () => {
		const ast = parseVisioFormula("Pages[ 'One' ]!Sheet.1!Width", { qualified: true }) as {
			reference: { page: string };
		};
		expect(ast.reference.page).toBe('One');
	});
});

describe('same-page cells next to a reader of an edited page', () => {
	const edit = [{ pageId: '0', shapeId: '1', cell: 'Width' }];
	const reads = cell('Width', 1, 'Pages[One]!Sheet.1!Width');
	const flaggedPage = (shapes: string) => {
		const roots = new Map([
			['0', page(`<Shape ID="1">${cell('Width', 1)}</Shape>`)],
			['1', page(shapes)],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		const diagnostics: { code: string; message: string }[] = [];
		try {
			recalculateVisioCells(roots, edit, { diagnostics });
		} catch {
			return true;
		}
		return diagnostics.length > 0;
	};
	it('recalculates a dynamic cell beside the reader', () => {
		const roots = new Map([
			['0', page(`<Shape ID="1">${cell('Width', 1)}</Shape>`)],
			[
				'1',
				page(
					`<Shape ID="1">${reads}</Shape><Shape ID="2">${cell('Width', 1, 'INDIRECT(&quot;Sheet.&quot;&amp;&quot;1!Width&quot;)')}</Shape>`,
				),
			],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		cellsNamed(roots.get('0')!, 'Width')[0]!.setAttribute('V', '5');
		recalculateVisioCells(roots, edit);
		expect(cellsNamed(roots.get('1')!, 'Width').map((node) => node.getAttribute('V'))).toEqual([
			'5',
			'5',
		]);
	});
	it('flags an unprovable cell beside the reader', () => {
		expect(
			flaggedPage(
				`<Shape ID="1">${reads}</Shape><Shape ID="2">${cell('Width', 1, 'Sheet.1!Width+0*Sheet.1!Foo!Bar')}</Shape>`,
			),
		).toBe(true);
	});
	it('flags formula markup beside the reader', () => {
		expect(flaggedPage(`<Shape ID="1">${reads}<Foo F="Sheet.1!Width"/></Shape>`)).toBe(true);
	});
	it('flags a formula too long to read on a reader page', () => {
		const long = `Sheet.1!Width${'+0'.repeat(5000)}`;
		expect(
			flaggedPage(`<Shape ID="1">${reads}</Shape><Shape ID="2">${cell('Width', 1, long)}</Shape>`),
		).toBe(true);
	});
	it('maps a computed page read to the usual refusal code', () => {
		const roots = new Map([
			['0', page(`<Shape ID="1">${cell('Width', 1)}</Shape>`)],
			[
				'1',
				page(
					`<Shape ID="1">${cell('Width', 1, 'INDIRECT(&quot;TheDoc!User.&quot;&amp;&quot;X&quot;)+Pages[One]!Sheet.1!Width')}</Shape>`,
				),
			],
		]);
		setVisioRecalculationContext(roots, createVisioRecalculationContext(pagesPart));
		try {
			recalculateVisioCells(roots, edit);
		} catch (error) {
			expect((error as { code?: string }).code).not.toBe('syntax');
		}
	});
});
