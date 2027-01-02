// @vitest-environment jsdom
// A column width typed on the Table Layout tab, columns distributed there or dragged: the other
// columns keep the widths they have on the page. Draft draws every section as wide as the last one,
// so what it shows of a table with a share of the text is not always that.
import { loadWordTableTools } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { expect, it, vi } from 'vitest';
import { setUpEditors } from './__fixtures__/picture-stories';
import { openBody } from './__fixtures__/table-stories';
import { columnsNow } from './table-columns-now';
import { drawnTableAt } from './table-resize-hit';
import { runTableTabAction } from './table-tab-actions';
import { tableTabContext } from './table-tab-context';
import { selectTableParts } from './table-tab-edits';

setUpEditors();

const PX = 1 / 15;
const THIRDS = [1500, 1500, 1500];
const sum = (widths: number[]) => widths.reduce((total, width) => total + width, 0);

const share = (fiftieths: number) => `<w:tblW w:w="${fiftieths}" w:type="pct"/>`;
const WHOLE = share(5000);
/** A table whose cells say `a0`, `a1`, ... and `b0`, `b1`, ... */
const table = (grid: number[], properties: string, last = '') => {
	const row = (name: string) =>
		`<w:tr>${grid
			.map(
				(width, index) =>
					`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${last && index === grid.length - 1 ? last : ''}<w:p><w:r><w:t>${name}${index}</w:t></w:r></w:p></w:tc>`,
			)
			.join('')}</w:tr>`;
	return `<w:tbl><w:tblPr>${properties}</w:tblPr><w:tblGrid>${grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${row('a')}${row('b')}</w:tbl>`;
};
const section = (columns = '', [width, height] = [12240, 15840]) =>
	`<w:sectPr><w:pgSz w:w="${width}" w:h="${height}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${columns}</w:sectPr>`;
const TWO = '<w:cols w:num="2" w:space="360"/>';
const UNEQUAL =
	'<w:cols w:num="2" w:space="360" w:equalWidth="0"><w:col w:w="3000" w:space="360"/><w:col w:w="6000"/></w:cols>';
/** The sections of the text: what is before ends the first one. */
const ends = (properties: string) => `<w:p><w:pPr>${properties}</w:pPr></w:p>`;

/** Opens `body` with the innermost table drawn with the columns `drawn`, the caret in its `a1`. */
async function open(body: string, drawn: number[], story?: 'header' | 'footnote') {
	const opened = await openBody(body, false, story);
	const { core, view } = opened;
	core.pages.setViewMode('draft');
	vi.spyOn(HTMLTableCellElement.prototype, 'getBoundingClientRect').mockImplementation(function (
		this: HTMLTableCellElement,
	) {
		const at = this.cellIndex;
		return new DOMRect(sum(drawn.slice(0, at)) * PX, 0, (drawn[at] ?? 0) * PX, 20);
	});
	const innermost = () => {
		let found: { node: Node; pos: number } | undefined;
		view.state.doc.descendants((node, pos) => {
			if (node.type.name === 'table') found = { node, pos };
		});
		return found!;
	};
	let inside = 0;
	view.state.doc.descendants((node, pos) => {
		if (node.textContent === 'a1' && node.type.name === 'paragraph') inside ||= pos + 1;
	});
	const { pos } = innermost();
	if (inside < pos)
		view.state.doc.nodesBetween(pos, view.state.doc.content.size, (node, at) => {
			if (node.textContent === 'a1' && node.type.name === 'paragraph' && at > pos) inside = at + 1;
		});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, inside)));
	const tools = await loadWordTableTools();
	return {
		...opened,
		tools,
		innermost,
		grid: () => JSON.parse(String(innermost().node.attrs.grid)) as number[],
		type: (twips: number) =>
			runTableTabAction(
				core,
				{ type: 'tableTab', key: 'size', dimension: 'width', value: twips / 1440 },
				tools,
			),
		distribute: () => {
			selectTableParts(view, tableTabContext(view.state)!, 'row');
			runTableTabAction(core, { type: 'tableTab', key: 'distributeColumns' }, tools);
		},
		/** The columns a drag starts from. */
		dragged: () => columnsNow(core, tools, view, drawnTableAt(view, innermost().pos, undefined)!),
	};
}

const BODY_END = '<w:p/>';
const WORD_DRAWN = [2380, 1263, 3283, 2454];
const WORD_GRID = [1320, 700, 1820, 1360];

// What is drawn is what the table has: Word 16, `Column.Width`.
it.each<[string, string, number[], number[]]>([
	[
		'as drawn, not as saved',
		table(WORD_GRID, WHOLE) + BODY_END,
		WORD_DRAWN,
		[2380, 1000, 3283, 2454],
	],
	[
		'100% in two columns',
		table(THIRDS, WHOLE) + BODY_END + section(TWO),
		THIRDS,
		[1500, 1000, 1500],
	],
	['50%', table(THIRDS, share(2500)) + BODY_END, THIRDS, [1500, 1000, 1500]],
	[
		'a width that differs from the grid',
		table(THIRDS, '<w:tblW w:w="9000" w:type="dxa"/>') + BODY_END,
		THIRDS,
		[1500, 1000, 1500],
	],
])('keeps the other columns when one is typed: %s', async (_name, body, drawn, expected) => {
	const { grid, type, dragged, innermost } = await open(body, drawn);
	expect(dragged()).toEqual({ widths: drawn, scale: 1 });
	type(1000);
	expect(grid()).toEqual(expected);
	expect(
		innermost()
			.node.child(1)
			.children.map((cell) => cell.attrs.widthTwips),
	).toEqual(expected);
});

// Draft shows these wider or narrower than their page does.
const WIDE: [number, number] = [15840, 12240];
it.each<[string, string, number[], number[]]>([
	[
		'two columns before one',
		table(THIRDS, WHOLE) + ends(section(TWO)) + BODY_END + section(),
		[3120, 3120, 3120],
		[1500, 1000, 1500],
	],
	[
		'two columns before one, with an old grid',
		table([500, 500, 500], WHOLE) + ends(section(TWO)) + BODY_END + section(),
		[3120, 3120, 3120],
		[1497, 1000, 1497],
	],
	[
		'landscape before portrait',
		table([4320, 4320, 4320], WHOLE) + ends(section('', WIDE)) + BODY_END + section(),
		[3120, 3120, 3120],
		[4320, 1000, 4320],
	],
	[
		'portrait before landscape',
		table([3120, 3120, 3120], WHOLE) + ends(section()) + BODY_END + section('', WIDE),
		[4320, 4320, 4320],
		[3120, 1000, 3120],
	],
	[
		'columns of different widths',
		table([1000, 1000, 1000], WHOLE) + BODY_END + section(UNEQUAL),
		[3120, 3120, 3120],
		[1000, 1000, 1000],
	],
])('does not take the widths that Draft shows: %s', async (_name, body, drawn, expected) => {
	const { grid, type, dragged } = await open(body, drawn);
	const { widths, scale } = dragged();
	// A drag goes as far as the pointer, in the widths of the page.
	expect(scale).toBeCloseTo(sum(drawn) / sum(widths!), 6);
	expect([widths![0], widths![2]]).toEqual([expected[0], expected[2]]);
	type(1000);
	expect(grid()).toEqual(expected);
});

it('takes what Draft shows of a table with its own width, whatever its section', async () => {
	const body =
		table(THIRDS, '<w:tblW w:w="6000" w:type="dxa"/>') + ends(section(TWO)) + BODY_END + section();
	const { grid, type } = await open(body, [2000, 2000, 2000]);
	type(1000);
	expect(grid()).toEqual([2000, 1000, 2000]);
});

it('fits a table that no page shows to its text column', async () => {
	const body = table([500, 500, 500], WHOLE) + ends(section(TWO)) + BODY_END + section();
	const { core, grid, type } = await open(body, THIRDS);
	vi.spyOn(core.pages, 'viewMode', 'get').mockReturnValue('print');
	type(1000);
	expect(grid()).toEqual([1497, 1000, 1497]);
});

it('keeps the saved widths in Web Layout, which is as wide as the window', async () => {
	const body = table([3120, 3120, 3120], WHOLE) + BODY_END;
	const { core, grid, type } = await open(body, [5000, 5000, 5000]);
	vi.spyOn(core.pages, 'viewMode', 'get').mockReturnValue('web');
	type(1000);
	expect(grid()).toEqual([3120, 1000, 3120]);
});

// The width boxes work on tables of the text; a border is dragged in the others too.
it('drags a table in a cell from the widths it has on the page', async () => {
	const inner = table([800, 800, 800], WHOLE);
	const around = (properties: string) => table([2000, 2500], properties, inner);
	const shown = [1700, 1700, 1700];
	const same = await open(around(WHOLE) + BODY_END, shown);
	expect(same.dragged()).toEqual({ widths: shown, scale: 1 });
	const tail = ends(section(TWO)) + BODY_END + section();
	const other = await open(around(WHOLE) + tail, shown);
	expect(other.dragged()).toEqual({ widths: [800, 800, 800], scale: 5100 / 2400 });
	// A table with a width of its own holds it whatever the section is.
	const fixed = await open(around('<w:tblW w:w="4500" w:type="dxa"/>') + tail, shown);
	expect(fixed.dragged()).toEqual({ widths: shown, scale: 1 });
});

it.each(['header', 'footnote'] as const)('drags a table in a %s', async (story) => {
	const shown = [3120, 3120, 3120];
	const { view, dragged } = await open(table(THIRDS, WHOLE) + BODY_END, shown, story);
	// Below the text in Draft a story has a width that is not that of its page.
	expect(dragged()).toEqual({ widths: THIRDS, scale: 9360 / 4500 });
	const around = view.dom.parentElement!;
	around.dataset.textBoxEditing = '';
	expect(dragged()).toEqual({ widths: shown, scale: 1 });
	delete around.dataset.textBoxEditing;
	around.classList.add('dve-print-page');
	expect(dragged()).toEqual({ widths: shown, scale: 1 });
});

it('shares the width of the columns evenly, in the widths of the page', async () => {
	const shown = await open(table(WORD_GRID, WHOLE) + BODY_END, WORD_DRAWN);
	shown.distribute();
	expect(shown.grid()).toEqual([2345, 2345, 2345, 2345]);
	const body = table([1000, 2000, 1500], WHOLE) + ends(section(TWO)) + BODY_END + section();
	const { grid, distribute } = await open(body, [2080, 4160, 3120]);
	distribute();
	expect(grid()).toEqual(THIRDS);
});

it('changes no other column by rounding, however often a width is typed', async () => {
	const even = [2340, 2340, 2340, 2340];
	// A border takes a part of a pixel from what is drawn.
	const drawn = [2339, 2338, 2341, 2332];
	const shared = await open(table(even, WHOLE) + BODY_END, drawn);
	shared.distribute();
	expect(shared.grid()).toEqual(even);
	const { grid, type, xml } = await open(table(even, WHOLE) + BODY_END, drawn);
	for (let time = 0; time < 10; time++) type(2880 - time);
	expect(grid()).toEqual([2340, 2871, 2340, 2340]);
	const saved = await xml();
	expect([...saved.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]))).toEqual(grid());
	expect([...saved.matchAll(/<w:tcW [^>]*w:w="(\d+)"/g)].map((m) => Number(m[1]))).toEqual([
		...grid(),
		...grid(),
	]);
});

it('takes the even columns of a table that has no grid yet, not their drawn pixels', async () => {
	const bare = (body: string) =>
		body.replace(/<w:tblGrid>.*?<\/w:tblGrid>/, '').replace(/<w:tcPr>.*?<\/w:tcPr>/g, '');
	const body = bare(table([1, 1, 1, 1], '')) + BODY_END;
	const { grid, type } = await open(body, [2336, 2336, 2336, 2336]);
	type(2880);
	expect(grid()).toEqual([2340, 2880, 2340, 2340]);
	const shared = await open(body, [2336, 2336, 2336, 2336]);
	shared.distribute();
	expect(shared.grid()).toEqual([2340, 2340, 2340, 2340]);
});

it('keeps the columns of a merged table when they are distributed in parts', async () => {
	const merged = table([1000, 2000, 1500], WHOLE).replace(
		'<w:tcW w:w="1500" w:type="dxa"/>',
		'<w:tcW w:w="1500" w:type="dxa"/><w:vMerge w:val="restart"/>',
	);
	const last = merged.lastIndexOf('<w:tcW w:w="1500" w:type="dxa"/>');
	const body = `${merged.slice(0, last)}<w:tcW w:w="1500" w:type="dxa"/><w:vMerge/>${merged.slice(last + '<w:tcW w:w="1500" w:type="dxa"/>'.length)}`;
	const { core, tools, grid } = await open(
		body + ends(section(TWO)) + BODY_END + section(),
		[2080, 4160, 3120],
	);
	runTableTabAction(core, { type: 'tableTab', key: 'distributeColumns' }, tools);
	expect(grid()).toEqual(THIRDS);
});
