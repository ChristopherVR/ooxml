import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutParagraphBox, LayoutTableBox } from './result';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const monospace: TextMeasurer = {
	widthOf: (text, font) => [...text].length * font.sizePx * 0.6,
	lineHeightOf: (font) => font.sizePx * 1.15,
};

// Word 16: a floating table 18.5 pt below the top of the paragraph after it. The paragraph's one
// line fits above the table, its 12 pt spacing after does not. Before mode 15 Word moves the line
// below the table, an empty mark as well (both at 115 pt, the table at 90.25 pt); from mode 15 on
// it keeps it above (72 pt). The table fills the text column.
it.each([
	[14, false, 'Short line', 'below', 9638],
	[14, false, 'Short line', 'beside', 4400],
	[15, false, 'Short line', 'above', 4400],
	[14, false, '', 'below', 9638],
	[15, false, '', 'above', 9638],
	[14, true, 'Short line', 'above', 9638],
	[15, false, 'Short line', 'above', 9638],
])(
	'puts the last line in mode %i (contextual spacing %s, text %j) %s a floating table',
	async (mode, contextualSpacing, text, side, width) => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body>` +
				'<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="370"/>' +
				`<w:tblW w:w="${width}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>` +
				`<w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
				'<w:p><w:pPr><w:pStyle w:val="Body"/><w:spacing w:after="240"/><w:jc w:val="center"/>' +
				(contextualSpacing ? '<w:contextualSpacing/>' : '') +
				'</w:pPr>' +
				(text ? `<w:r><w:t>${text}</w:t></w:r>` : '') +
				'</w:p>' +
				(contextualSpacing
					? '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:t>Same style</w:t></w:r></w:p>'
					: '') +
				'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1134" w:bottom="1440" w:left="1134"/></w:sectPr>' +
				'</w:body></w:document>',
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		model.compatibilityMode = mode;
		const blocks = layoutDocumentModel(model, monospace).pages[0]!.columns[0]!.blocks;
		const table = blocks.find((block): block is LayoutTableBox => block.kind === 'table')!;
		const paragraph = blocks.find(
			(block): block is LayoutParagraphBox => block.kind === 'paragraph',
		)!;
		const line = paragraph.lines[0]!;
		const top = paragraph.yPx + line.yPx;
		if (side === 'below') expect(top).toBeGreaterThanOrEqual(table.yPx + table.heightPx - 1e-6);
		else {
			expect(top + line.heightPx).toBeLessThanOrEqual(table.yPx + 1e-6);
			if (width === 4400) {
				const anchor = line.horizontalAlignment!;
				if (side === 'beside') expect(anchor.leftPx).toBeGreaterThan(250);
				else expect(anchor.leftPx).toBe(0);
			}
		}
	},
);

// Only the paragraphs after a floating table (its anchor and on) clear it with their spacing after
// before mode 15: a paragraph before it in the document is laid out before the table is placed.
// Here the table rises into that paragraph's spacing after (tblpY -200 from the paragraph after
// it). Moving the paragraph below the table moved the table's own anchor down too; in a Persian
// report of the Word corpus that opened a 15th page in the viewer where Word has 14.
it('leaves the paragraph before a legacy floating table above it', async () => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>` +
			'<w:p><w:pPr><w:spacing w:after="240"/></w:pPr><w:r><w:t>Before</w:t></w:r></w:p>' +
			'<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="-200"/>' +
			'<w:tblW w:w="9638" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9638"/></w:tblGrid>' +
			'<w:tr><w:tc><w:tcPr><w:tcW w:w="9638" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
			'<w:p><w:r><w:t>After</w:t></w:r></w:p>' +
			'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1134" w:bottom="1440" w:left="1134"/></w:sectPr>' +
			'</w:body></w:document>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	model.compatibilityMode = 14;
	const blocks = layoutDocumentModel(model, monospace).pages[0]!.columns[0]!.blocks;
	const table = blocks.find((block): block is LayoutTableBox => block.kind === 'table')!;
	const before = blocks.find((block): block is LayoutParagraphBox => block.kind === 'paragraph')!;
	const line = before.lines[0]!;
	expect(before.yPx + line.yPx).toBe(0);
	expect(before.yPx + line.yPx + line.heightPx).toBeLessThanOrEqual(table.yPx + 1e-6);
});
