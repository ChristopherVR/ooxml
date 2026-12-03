// Word grows the last row of a vertical merge and flows its story alongside the other rows.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 20 };
const p = (text: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (body: string, props = '') => `<w:tc><w:tcPr>${props}</w:tcPr>${body}</w:tc>`;
const tr = (cells: string, trPr = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cells}</w:tr>`;

async function tableFragments(rows: string, prefix = '', paper = ''): Promise<LayoutTableBox[]> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${prefix}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl><w:sectPr>${paper}</w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, measurer).pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.filter((block): block is LayoutTableBox => block.kind === 'table'),
		),
	);
}

function tables(mergedLines: number): Promise<LayoutTableBox[]> {
	const merged = Array.from({ length: mergedLines }, (_, i) => p(`m${i}`)).join('');
	return tableFragments(
		tr(tc(merged, '<w:vMerge w:val="restart"/>') + tc(p('a'))) +
			tr(tc('<w:p/>', '<w:vMerge/>') + tc(p('b'))) +
			tr(tc(p('c')) + tc(p('d'))),
	);
}

function cellText(fragment: LayoutTableBox, cell: number): string[] {
	return fragment.rows.flatMap((row) =>
		(row.cells[cell] ?? [])
			.flatMap((box) => box.lines.map((line) => line.fragments.map((run) => run.text).join('')))
			.filter(Boolean),
	);
}

describe('rows spanned by a vertical merge', () => {
	it('measures hidden marks in fully merged rows with the default paragraph style', async () => {
		const rowHeight = '<w:trHeight w:val="293"/>';
		const rowHeightExact = '<w:trHeight w:val="293" w:hRule="exact"/>';
		const start = '<w:vMerge w:val="restart"/><w:hideMark/>';
		const next = '<w:vMerge/><w:hideMark/>';
		const rows =
			tr(tc(p('Heading'), start) + tc(p('Value'), start), rowHeight) +
			tr(tc(p(''), next) + tc(p(''), next), rowHeightExact) +
			tr(tc(p('Following')) + tc(p('After')));
		const xml = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
		const docx = await JSZip.loadAsync(await packProbe(xml, undefined, 15, false));
		const styles = await docx.file('word/styles.xml')!.async('string');
		docx.file('word/styles.xml', styles.replace('w:after="0"', 'w:after="160"'));
		const { model } = await loadDocx(await docx.generateAsync({ type: 'uint8array' }));
		const box = layoutDocumentModel(model, measurer).pages[0]?.columns[0]?.blocks[0];
		expect(box?.kind).toBe('table');
		if (box?.kind !== 'table') return;
		// The mark adds the default 8 pt of after-spacing to its 20 px line. The exact row keeps 293 twips.
		expect(box.rows[0]?.heightPx).toBeCloseTo(20 + 160 / 15, 6);
		expect(box.rows[1]?.heightPx).toBeCloseTo(293 / 15, 6);
	});

	it('leaves rows alone when the merged text fits the rows it covers', async () => {
		const [table] = await tables(2);
		expect(table!.rows.map((row) => row.heightPx)).toEqual([20, 20, 20]);
	});

	it('grows only the last spanned row for taller merged text', async () => {
		const [table] = await tables(5);
		// Five lines (100 px) over two rows of one line each: the first keeps its own height.
		expect(table!.rows.map((row) => row.heightPx)).toEqual([20, 80, 20]);
		expect(table!.heightPx).toBe(120);
	});

	it('keeps all the text of a merge that spans several pages', async () => {
		const fragments = await tables(120);
		expect(fragments.length).toBeGreaterThan(1);
		expect(
			fragments.flatMap((table) => cellText(table, 0)).filter((text) => text.startsWith('m')),
		).toEqual(Array.from({ length: 120 }, (_, i) => `m${i}`));
	});

	it('lays out neighboring rows on the same page as a continuing merged story', async () => {
		const mergedLines = Array.from({ length: 15 }, (_, i) => `m${i}`);
		const rows = Array.from({ length: 5 }, (_, i) => {
			const merge =
				i === 0
					? tc(mergedLines.map(p).join(''), '<w:vMerge w:val="restart"/>')
					: tc('<w:p/>', '<w:vMerge/>');
			return tr(tc(p(`r${i}a`) + p(`r${i}b`)) + merge);
		}).join('');
		const paper = '<w:pgSz w:w="7200" w:h="5040"/><w:pgMar w:top="720" w:bottom="720"/>';
		const fragments = await tableFragments(
			rows + tr(tc(p('tail')) + tc(p('end'))),
			p('intro').repeat(8),
			paper,
		);
		expect(fragments.map((fragment) => cellText(fragment, 0))).toEqual([
			['r0a', 'r0b', 'r1a', 'r1b'],
			['r2a', 'r2b', 'r3a', 'r3b', 'r4a', 'r4b', 'tail'],
		]);
		expect(fragments.map((fragment) => cellText(fragment, 1))).toEqual([
			mergedLines.slice(0, 4),
			[...mergedLines.slice(4), 'end'],
		]);
		expect(fragments[1]?.rows[0]?.geometry?.[1]?.mergeRows).toBe(3);
	});

	it('keeps the text of a merged story when the last row reflows in a narrower column', async () => {
		const mergedLines = Array.from({ length: 23 }, (_, i) => `m${i}`);
		const rows =
			tr(tc(mergedLines.map(p).join(''), '<w:vMerge w:val="restart"/>') + tc(p('r0'))) +
			Array.from({ length: 4 }, (_, i) =>
				tr(tc('<w:p/>', '<w:vMerge/>') + tc(p(`r${i + 1}`))),
			).join('');
		const paper =
			'<w:pgSz w:w="13800" w:h="5040"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/>' +
			'<w:cols w:num="2" w:equalWidth="0"><w:col w:w="6120" w:space="240"/><w:col w:w="6000"/></w:cols>';
		const fragments = await tableFragments(rows, p('intro').repeat(2), paper);
		expect(fragments[0] && cellText(fragments[0], 1)).toEqual(['r0', 'r1', 'r2', 'r3', 'r4']);
		expect(fragments.flatMap((fragment) => cellText(fragment, 0))).toEqual(mergedLines);
	});
});
