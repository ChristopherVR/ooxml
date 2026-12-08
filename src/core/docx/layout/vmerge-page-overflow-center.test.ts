import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import { cellVerticalOffset, type LayoutTableBox } from './result';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const grid = '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>';
const tc = (body: string, properties = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${properties}</w:tcPr>${body}</w:tc>`;

const lines = (label: string, count: number) =>
	Array.from({ length: count }, (_, i) => p(`${label} ${i + 1}`)).join('');

async function tables(
	align: 'top' | 'center',
	fragment: 'split-row' | 'row-boundary' = 'split-row',
): Promise<LayoutTableBox[]> {
	const rowBoundary = fragment === 'row-boundary';
	const fillers = lines('Filler', rowBoundary ? 43 : 40);
	const merge = lines('Merged line', rowBoundary ? 8 : 20);
	const rows = Array.from({ length: rowBoundary ? 7 : 4 }, (_, i) => {
		const vMerge = i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>';
		const props = `${vMerge}<w:vAlign w:val="${align}"/>`;
		const rowProps = rowBoundary
			? '<w:trPr><w:cantSplit/><w:trHeight w:val="360" w:hRule="atLeast"/></w:trPr>'
			: '';
		return `<w:tr>${rowProps}${tc(p(`Row ${i + 1}`))}${tc(i ? '<w:p/>' : merge, props)}</w:tr>`;
	}).join('');
	return layoutTableFragments(fillers, rows);
}

async function layoutTableFragments(fillers: string, rows: string): Promise<LayoutTableBox[]> {
	const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
		.map((edge) => `<w:${edge} w:val="single" w:sz="4"/>`)
		.join('');
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>${fillers}<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>${grid}${rows}</w:tbl><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	return openTableFragments(await zip.generateAsync({ type: 'uint8array' }));
}

async function openTableFragments(bytes: Uint8Array): Promise<LayoutTableBox[]> {
	const { model } = await loadDocx(bytes);
	return layoutDocumentModel(model, {
		widthOf: (value) => value.length * 6,
		lineHeightOf: () => 18.4,
	}).pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.filter((block): block is LayoutTableBox => block.kind === 'table'),
		),
	);
}

function exact(runText: string, line: number, widow = true, keepNext = false): string {
	return `<w:p><w:pPr>${keepNext ? '<w:keepNext/>' : ''}<w:widowControl w:val="${widow ? 1 : 0}"/><w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>${runText}</w:r></w:p>`;
}

function exactSevenRowMerge(merge: string, available: number): Promise<LayoutTableBox[]> {
	const fillers = exact('<w:t>Before</w:t>', 13958 - available);
	const rows = Array.from({ length: 7 }, (_, i) => {
		const vMerge = i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>';
		return `<w:tr>${tc(exact(`<w:t>Anchor ${i + 1}</w:t>`, 380))}${tc(i ? '<w:p/>' : merge, `${vMerge}<w:vAlign w:val="center"/>`)}</w:tr>`;
	}).join('');
	return layoutTableFragments(fillers, rows);
}

function widowTable(widow: boolean): Promise<LayoutTableBox[]> {
	return exactSevenRowMerge(
		exact(
			Array.from({ length: 6 }, (_, i) => `<w:t>Merged line ${i + 1}</w:t>`).join('<w:br/>'),
			300,
			widow,
		),
		1720,
	);
}

const placedLines = (table: LayoutTableBox, column = 1) =>
	table.rows
		.flatMap((row) =>
			(row.cells[column] ?? []).flatMap((box) =>
				box.lines.map((line) =>
					line.fragments
						.map((fragment) => fragment.text)
						.join('')
						.trim(),
				),
			),
		)
		.filter(Boolean);

describe('a vertically centred merge whose last row overflows the page (#801)', () => {
	it('starts the overflowing merge at the same top as top-aligned text', async () => {
		const centred = await tables('center');
		const top = await tables('top');
		expect(centred).toHaveLength(2);
		expect(top).toHaveLength(2);
		const first = centred[0]!.rows[0]!;
		const topFirst = top[0]!.rows[0]!;
		expect(first.cells[1]).toHaveLength(10);
		expect(topFirst.cells[1]).toHaveLength(10);
		const words = centred.flatMap((part) =>
			part.rows.flatMap((row) =>
				(row.cells[1] ?? []).map((box) =>
					box.lines
						.map((line) => line.fragments.map((fragment) => fragment.text).join(''))
						.join(''),
				),
			),
		);
		expect(words).toEqual(Array.from({ length: 20 }, (_, i) => `Merged line ${i + 1}`));
		expect(
			first.cells[1]![0]!.yPx + cellVerticalOffset(first.geometry![1]!, first.heightPx),
		).toBeCloseTo(topFirst.cells[1]![0]!.yPx, 5);
	});

	it('top-aligns the carried text after a break between merged rows', async () => {
		const centred = await tables('center', 'row-boundary');
		const top = await tables('top', 'row-boundary');
		expect(centred).toHaveLength(2);
		expect(top).toHaveLength(2);
		const first = centred[0]!.rows[0]!;
		expect(cellVerticalOffset(first.geometry![1]!, first.heightPx)).toBeGreaterThan(0);
		const continuation = centred[1]!.rows[0]!;
		const topContinuation = top[1]!.rows[0]!;
		expect(continuation.geometry![1]!.mergeRows).toBeGreaterThan(1);
		expect(continuation.cells[1]!.length).toBeGreaterThan(0);
		expect(continuation.cells[1]).toEqual(topContinuation.cells[1]);
		expect(cellVerticalOffset(continuation.geometry![1]!, continuation.heightPx)).toBe(0);
	});

	it('keeps two carried lines from a six-line paragraph with widow control enabled', async () => {
		// Native Word 16 mode 15: four anchor rows on page one in both cases,
		// but with widow control it moves an extra line of the merged paragraph.
		const enabled = await widowTable(true);
		const disabled = await widowTable(false);
		for (const fragments of [enabled, disabled]) {
			expect(fragments.map((table) => table.rows.length)).toEqual([4, 3]);
			expect(fragments.flatMap((table) => placedLines(table))).toEqual(
				Array.from({ length: 6 }, (_, i) => `Merged line ${i + 1}`),
			);
		}
		expect(enabled.map((table) => placedLines(table).length)).toEqual([4, 2]);
		expect(disabled.map((table) => placedLines(table).length)).toEqual([5, 1]);
		const row = enabled[0]!.rows[0]!;
		expect(cellVerticalOffset(row.geometry![1]!, row.heightPx)).toBeGreaterThan(0);
	});

	it.each([
		[310, [5, 1]],
		[312, [4, 2]],
	])(
		'keeps the closing border below the merged lines left on the page (%i twip lines)',
		async (line, counts) => {
			// Word 16 mode 15: the four anchor rows leave 1550 twips between the merge's top and
			// bottom borders. Five 310-twip lines fit there; five 312-twip lines would reach into
			// the 10-twip bottom border, so Word keeps four.
			const labels = Array.from({ length: 6 }, (_, i) => `Merged line ${i + 1}`);
			const fragments = await exactSevenRowMerge(
				labels.map((label) => exact(`<w:t>${label}</w:t>`, line, false)).join(''),
				1720,
			);
			expect(fragments.map((table) => table.rows.length)).toEqual([4, 3]);
			expect(fragments.map((table) => placedLines(table).length)).toEqual(counts);
		},
	);

	it('moves a keep-next chain in the merged story and centers the lines left behind', async () => {
		const labels = Array.from({ length: 10 }, (_, i) => `Merged line ${i + 1}`);
		const layout = (keep: boolean) =>
			exactSevenRowMerge(
				labels
					.map((label, i) => exact(`<w:t>${label}</w:t>`, 240, true, keep && (i === 4 || i === 5)))
					.join(''),
				1780,
			);
		const kept = await layout(true);
		const unkept = await layout(false);
		// Word 16 leaves four ordinary anchor cells on page one in both controls,
		// but moves merged paragraphs five and six as a group with paragraph seven.
		expect(kept.map((table) => table.rows.length)).toEqual([4, 3]);
		expect(unkept.map((table) => table.rows.length)).toEqual([4, 3]);
		expect(kept.map((table) => placedLines(table))).toEqual([labels.slice(0, 4), labels.slice(4)]);
		expect(unkept.map((table) => placedLines(table))).toEqual([
			labels.slice(0, 6),
			labels.slice(6),
		]);
		const first = kept[0]!.rows[0]!;
		expect(cellVerticalOffset(first.geometry![1]!, first.heightPx)).toBeGreaterThan(10);
	});

	it('keeps three top-aligned lines beside three authored minimum-height anchor rows', async () => {
		const file = new URL(
			'../__fixtures__/vmerge-minimum-rows/top-aligned-bare-continuation.docx',
			import.meta.url,
		);
		const pages = await openTableFragments(readFileSync(file));
		const anchors = pages.map((table) => placedLines(table, 0));
		expect(anchors).toEqual([
			['Anchor 01', 'Anchor 02', 'Anchor 03'],
			['Anchor 04', 'Anchor 05', 'Anchor 06', 'Anchor 07'],
		]);
		const text = pages.map((table) => placedLines(table));
		expect(text).toEqual([
			['Merged line 01', 'Merged line 02', 'Merged line 03'],
			['Merged line 04', 'Merged line 05', 'Merged line 06'],
		]);
	});
});

describe('the edges a vertical merge hides', () => {
	it('keep the room of a thick bottom border of the merged cells at every row inside it', async () => {
		// Word 16 mode 15: a 3 pt bottom border on the merged cells (0.5 pt inside lines) makes each
		// row of the merge 2.5 pt taller, though it only shows below the merge.
		const pitch = async (cellBorders: string) => {
			const rows = Array.from({ length: 3 }, (_, i) => {
				const vMerge = i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>';
				return `<w:tr>${tc(p(`Row ${i + 1}`))}${tc(i ? '<w:p/>' : p('Merged'), `${vMerge}${cellBorders}`)}</w:tr>`;
			}).join('');
			const [table] = await layoutTableFragments('', rows);
			return table!.rows[2]!.yPx - table!.rows[1]!.yPx;
		};
		const thick = await pitch('<w:tcBorders><w:bottom w:val="single" w:sz="24"/></w:tcBorders>');
		expect(thick - (await pitch(''))).toBeCloseTo((2.5 * 4) / 3, 5);
	});
});
