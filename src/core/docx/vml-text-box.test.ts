import { describe, expect, it } from 'vitest';
import { zipSync } from 'fflate';
import { loadDocx } from './parse';
import { exportDocxPdf } from './pdf-export';
import { createFakeMeasurer, layoutDocumentModel } from './layout';

function minimalDocx(bodyXml: string): Uint8Array {
	const enc = (s: string) => new TextEncoder().encode(s);
	return zipSync({
		'[Content_Types].xml': enc(
			`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
		),
		'_rels/.rels': enc(
			`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
		),
		'word/document.xml': enc(
			`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body>${bodyXml}</w:body></w:document>`,
		),
	});
}

describe('VML-only text boxes in PDF export (#511)', () => {
	it.each([
		['top', 4.5],
		['center', 207.75],
	])('aligns the %s of a grouped hairline freeform by its outer joins', async (align, topPt) => {
		const { model } = await loadDocx(
			minimalDocx(`
			<w:p><w:r><w:pict>
				<v:group style="position:absolute;width:200pt;height:200pt;mso-position-horizontal:left;mso-position-horizontal-relative:page;mso-position-vertical:${align};mso-position-vertical-relative:page" coordsize="200,200">
					<v:shape style="position:absolute;width:200;height:200" coordsize="200,200" strokeweight="0" path="m100,0l120,200,80,200,100,0xm59,30l70,30,70,40,59,40xe"/>
				</v:group>
			</w:pict></w:r></w:p>
			<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>`),
		);
		const shape = layoutDocumentModel(model, createFakeMeasurer()).pages[0]?.floats?.[0];
		expect(shape?.yPx).toBeCloseTo(topPt / 0.75, 8);
		expect(shape?.widthPx).toBeCloseTo(200 / 0.75, 8);
	});

	it('fits unwrapped text without changing the shape height and honors its middle anchor', async () => {
		const { model } = await loadDocx(
			minimalDocx(`
			<w:p><w:r><w:pict>
				<v:rect style="position:absolute;margin-left:12pt;margin-top:12pt;width:180pt;height:60pt;mso-wrap-style:none;v-text-anchor:middle">
					<v:textbox><w:txbxContent><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:txbxContent></v:textbox>
				</v:rect>
			</w:pict></w:r></w:p>`),
		);
		const page = layoutDocumentModel(model, createFakeMeasurer()).pages[0];
		const box = page?.floats?.[0];
		expect(box?.widthPx).toBeLessThan(240);
		expect(box?.heightPx).toBe(80);
		expect(box?.textBoxLayout?.blocks[0]?.yPx).toBeGreaterThan(0);
	});

	it('positions text inside the resized ellipse', async () => {
		const { model } = await loadDocx(
			minimalDocx(`
			<w:p><w:r><w:pict>
				<v:oval stroked="f" style="position:absolute;width:180pt;height:60pt;mso-wrap-style:none">
					<v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:txbxContent></v:textbox>
				</v:oval>
			</w:pict></w:r></w:p>`),
		);
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const box = pages[0]?.floats?.[0]?.textBoxLayout;
		expect(box?.widthPx).toBeLessThan(240);
		expect(box?.frame.xPx).toBeCloseTo((box?.widthPx ?? 0) * (0.5 - Math.SQRT2 / 4), 2);
	});

	it('spaces the text box paragraphs on the grid of the anchor section', async () => {
		const { model } = await loadDocx(
			minimalDocx(`
			<w:p><w:r><w:pict>
				<v:rect style="position:absolute;width:180pt;height:120pt">
					<v:textbox><w:txbxContent>
						<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>
						<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>
					</w:txbxContent></v:textbox>
				</v:rect>
			</w:pict></w:r></w:p>
			<w:sectPr><w:docGrid w:type="lines" w:linePitch="480"/></w:sectPr>`),
		);
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const blocks = pages[0]?.floats?.[0]?.textBoxLayout?.blocks;
		expect(blocks?.map((block) => block.yPx)).toEqual([0, 32]);
	});

	it('parses and exports v:rect, v:oval, and v:group text boxes to PDF', async () => {
		const docx = minimalDocx(`
			<w:p>
				<w:r>
					<w:pict>
						<v:rect id="r1" style="position:absolute;margin-left:12pt;margin-top:12pt;width:180pt;height:60pt" fillcolor="#eef4ff" strokecolor="#224488">
							<v:textbox><w:txbxContent><w:p><w:r><w:t>VML Rect Text</w:t></w:r></w:p></w:txbxContent></v:textbox>
						</v:rect>
					</w:pict>
				</w:r>
				<w:r>
					<w:pict>
						<v:group style="position:absolute;margin-left:12pt;margin-top:90pt;width:200pt;height:80pt" coordorigin="0,0" coordsize="200,80">
							<v:oval style="left:0;top:0;width:100;height:80" fillcolor="#ffe0e0">
								<v:textbox><w:txbxContent><w:p><w:r><w:t>Grouped Label</w:t></w:r></w:p></w:txbxContent></v:textbox>
							</v:oval>
						</v:group>
					</w:pict>
				</w:r>
				<w:r><w:t>Body text</w:t></w:r>
			</w:p>
		`);
		const loaded = await loadDocx(docx);
		const para = loaded.model.blocks[0];
		expect(para?.type).toBe('paragraph');
		if (para?.type === 'paragraph') {
			expect(para.runs[0]?.image?.textBoxContent?.blocks).toHaveLength(1);
			expect(para.runs[1]?.image?.shape?.groupChildren).toHaveLength(1);
		}
		const { bytes, report } = await exportDocxPdf(loaded.model);
		expect(report.pages).toBe(1);
		expect(new TextDecoder('latin1').decode(bytes)).toContain('%PDF-');
	});
});
