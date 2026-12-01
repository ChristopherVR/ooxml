import { describe, expect, it } from 'vitest';
import { zipSync } from 'fflate';
import { loadDocx } from './parse';
import { adaptDocumentModel, createFakeMeasurer, layoutDocument } from './layout';
import { exportDocxPdf } from './pdf-export';
import { encodePng } from '../drawingml/raster-encode';

function minimalDocx(bodyXml: string, extra: Record<string, Uint8Array> = {}): Uint8Array {
	const enc = (s: string) => new TextEncoder().encode(s);
	return zipSync({
		'[Content_Types].xml': enc(
			`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
		),
		'_rels/.rels': enc(
			`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
		),
		'word/document.xml': enc(
			`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}</w:body></w:document>`,
		),
		...extra,
	});
}

describe('table cell vAlign with wrapNone float (#535) and compound table borders (#536)', () => {
	it('aligns a wrapNone floating picture inside a bottom/center vAlign cell without growing the row (#535)', async () => {
		const enc = (s: string) => new TextEncoder().encode(s);
		const png = encodePng(10, 10, new Uint8Array(10 * 10 * 3));
		// 10 lines on left (~160px tall), 1 wrapNone picture (80px tall = 762000 EMU) in bottom-aligned right cell
		const leftParas = Array.from(
			{ length: 10 },
			(_, i) => `<w:p><w:r><w:t>Line ${i + 1}</w:t></w:r></w:p>`,
		).join('');
		const docx = minimalDocx(
			`<w:tbl>
				<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
				<w:tr>
					<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${leftParas}</w:tc>
					<w:tc>
						<w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>
						<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="762000" cy="762000"/><wp:wrapNone/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="762000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>
					</w:tc>
				</w:tr>
			</w:tbl>`,
			{
				'word/_rels/document.xml.rels': enc(
					`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>`,
				),
				'word/media/p.png': png,
			},
		);
		const loaded = await loadDocx(docx);
		const laid = layoutDocument(adaptDocumentModel(loaded.model), createFakeMeasurer());
		const table = laid.pages[0]?.columns[0]?.blocks[0];
		expect(table?.kind).toBe('table');
		if (table?.kind === 'table') {
			const row = table.rows[0]!;
			const rightGeom = row.geometry![1]!;
			// contentHeightPx must include the 80px float height so bottom alignment keeps the float inside the row
			expect(rightGeom.contentHeightPx).toBeGreaterThanOrEqual(80);
			expect(rightGeom.contentHeightPx).toBeLessThan(row.heightPx);
		}
	});

	it('resolves compound table borders (triple, thinThickSmallGap, double) with multiple bands (#536)', async () => {
		const docx = minimalDocx(
			`<w:tbl>
				<w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>
				<w:tr>
					<w:tc>
						<w:tcPr>
							<w:tcW w:w="6000" w:type="dxa"/>
							<w:tcBorders>
								<w:top w:val="triple" w:sz="12" w:space="0" w:color="000000"/>
								<w:bottom w:val="thinThickSmallGap" w:sz="12" w:space="0" w:color="000000"/>
								<w:left w:val="double" w:sz="12" w:space="0" w:color="000000"/>
							</w:tcBorders>
						</w:tcPr>
						<w:p><w:r><w:t>Compound borders</w:t></w:r></w:p>
					</w:tc>
				</w:tr>
			</w:tbl>`,
		);
		const loaded = await loadDocx(docx);
		const adapted = adaptDocumentModel(loaded.model);
		const table = adapted.sections[0]?.blocks[0];
		expect(table?.kind).toBe('table');
		if (table?.kind === 'table') {
			const borders = table.rows[0]?.cells[0]?.borders;
			// triple = 3 strokes + 2 gaps = 5 entries
			expect(borders?.top?.compound).toHaveLength(5);
			// thinThickSmallGap = 2 strokes + 1 gap = 3 entries
			expect(borders?.bottom?.compound).toHaveLength(3);
			// double = 2 strokes + 1 gap = 3 entries
			expect(borders?.left?.compound).toHaveLength(3);
		}
		const { bytes } = await exportDocxPdf(loaded.model);
		expect(new TextDecoder('latin1').decode(bytes)).toContain('%PDF-');
	});
});
