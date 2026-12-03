import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';
import { twips } from './units';
import { packProbe } from './word-spacing-docs';

const measurer = {
	...createFakeMeasurer({ lineHeightFactor: 13.44 / 11 }),
	ascentOf: ({ sizePx }: { sizePx: number }) => (sizePx * 10.44) / 11,
};

const paragraph = (text: string, spacing = 240, rule = 'auto', snap?: boolean) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${spacing}" w:lineRule="${rule}"/>${snap === undefined ? '' : `<w:snapToGrid w:val="${Number(snap)}"/>`}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

const section = (type: string, pitch: number, extra = '') =>
	`<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/><w:docGrid w:type="${type}" w:linePitch="${pitch}" ${extra}/></w:sectPr>`;

describe('Word document line grid', () => {
	it.each([
		[
			'lines',
			323,
			[83.88, 100.08, 116.16, 130.94, 144.38, 159.26, 183.38, 207.62, 221.54, 235.82, 259.7, 275.9],
		],
		[
			'lines',
			200,
			[85.8, 105.84, 125.78, 142.46, 155.9, 172.7, 192.62, 212.66, 228.5, 244.7, 268.58, 288.62],
		],
		[
			'default',
			323,
			[82.44, 95.88, 109.32, 122.78, 136.1, 149.54, 162.98, 189.86, 202.46, 215.3, 239.3, 252.74],
		],
	] as const)('matches Word baselines for %s at a pitch of %i twips', async (type, pitch, word) => {
		const body = [
			paragraph('StartPlain'),
			paragraph('SingleNormal'),
			paragraph('SingleBefore'),
			paragraph('NoSnap', 240, 'auto', false),
			paragraph('NoSnapSecond', 240, 'auto', false),
			paragraph('AfterOff'),
			paragraph('DblStart', 480, 'auto', true),
			paragraph('AfterDouble'),
			paragraph('ExactStart', 240, 'exact', true),
			paragraph('AfterExact'),
			paragraph('MinStart', 480, 'atLeast', true),
			paragraph('AfterMin'),
		].join('');
		const { model } = await loadDocx(await packProbe(body, section(type, pitch), 15, false));
		const page = layoutDocumentModel(model, measurer).pages[0]!;
		const baselines = page.columns[0]!.blocks.flatMap((box) =>
			box.kind === 'paragraph'
				? box.lines.map((line) => (page.marginTopPx + box.yPx + line.yPx + line.baselinePx!) * 0.75)
				: [],
		);
		expect(baselines).toHaveLength(word.length);
		baselines.forEach((value, index) => expect(Math.abs(value - word[index]!)).toBeLessThan(0.18));
	});

	it.each([false, true])('uses the section grid in cells when enabled: %s', async (adjust) => {
		const row = (text: string, snap?: boolean) =>
			`<w:tr><w:tc>${paragraph(text, 240, 'auto', snap)}${paragraph('Again', 240, 'auto', snap)}</w:tc></w:tr>`;
		const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="7200"/></w:tblGrid>${row('Default')}${row('Off', false)}${row('On', true)}</w:tbl>`;
		const bytes = await packProbe(table, section('lines', 323), 15, false);
		const zip = await JSZip.loadAsync(bytes);
		if (adjust) {
			const settings = await zip.file('word/settings.xml')!.async('string');
			zip.file(
				'word/settings.xml',
				settings.replace('<w:compat>', '<w:compat><w:adjustLineHeightInTable/>'),
			);
		}
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const box = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0];
		if (box?.kind !== 'table') throw new Error('Expected a table');
		const gapPt = box.rows.map(({ cells }) => (cells[0]![1]!.yPx - cells[0]![0]!.yPx) * 0.75);
		const wordGaps = adjust ? [16.2, 13.46, 16.2] : [13.44, 13.46, 13.44];
		gapPt.forEach((value, index) => expect(Math.abs(value - wordGaps[index]!)).toBeLessThan(0.08));
	});

	it('preserves inherited opt-out and edited grid properties on save', async () => {
		const bytes = await packProbe(
			'<w:p><w:pPr><w:pStyle w:val="OffGrid"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>',
			section('linesAndChars', 323, 'w:charSpace="-16"'),
			15,
			false,
		);
		const zip = await JSZip.loadAsync(bytes);
		const styles = await zip.file('word/styles.xml')!.async('string');
		zip.file(
			'word/styles.xml',
			styles.replace(
				'</w:styles>',
				'<w:style w:type="paragraph" w:styleId="OffGrid"><w:name w:val="Off Grid"/><w:pPr><w:snapToGrid w:val="0"/></w:pPr></w:style></w:styles>',
			),
		);
		const source = await zip.generateAsync({ type: 'uint8array' });
		const loaded = await loadDocx(source);
		expect(await loaded.save()).toEqual(source);
		const editable = structuredClone(loaded.model);
		const grid = editable.sections![0]!.documentLineGrid!;
		expect(grid).toEqual({ type: 'linesAndChars', pitchTwips: 323, characterPitchDelta: -16 });
		grid.pitchTwips = twips(400);
		const { model } = await loadDocx(await loaded.save(editable));
		expect(model.sections![0]!.documentLineGrid).toEqual({ ...grid, pitchTwips: 400 });
		const box = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
		expect(box.heightPx * 0.75).toBeCloseTo(13.44);
	});
});
