// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { writeZipIncrementalSync } from '../../opc/zip-archive';
import { openPdf } from '../../pdf/index';
import { loadDocx, signedTwips, twips } from '../index';
import { at, expectParagraph, must } from '../test-support/access';
import { exportDocxPdf } from './index';

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';

function makeShapeXml(wEmu: number, hEmu: number, caption = ''): string {
	return `<wps:wsp>
  <wps:cNvPr id="2" name="Box"/>
  <wps:cNvSpPr txBox="1"/>
  <wps:spPr>
    <a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </wps:spPr>
  <wps:txbx>
    <w:txbxContent>
      <w:p>
        <w:r>
          <w:rPr>
            <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
            <w:b/>
            <w:color w:val="FFFFFF"/>
            <w:sz w:val="36"/>
          </w:rPr>
          <w:t>Big </w:t>
        </w:r>
        <w:r>
          <w:rPr>
            <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
            <w:color w:val="FFFFFF"/>
            <w:sz w:val="16"/>
          </w:rPr>
          <w:t>Small </w:t>
        </w:r>
        <w:r>
          <w:rPr>
            <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
            <w:i/>
            <w:color w:val="FFFF00"/>
            <w:sz w:val="24"/>
          </w:rPr>
          <w:t>Yellow</w:t>
        </w:r>
      </w:p>
      ${caption}
    </w:txbxContent>
  </wps:txbx>
  <wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"/>
</wps:wsp>`;
}

function makeDocxBytes(
	grouped: boolean,
	shape: boolean | { box: string; body: string } = false,
): Uint8Array {
	const ellipse = shape === true;
	const fields = typeof shape === 'object' ? shape : undefined;
	const wEmu = ellipse ? 542925 : 3657600;
	const hEmu = ellipse ? 504825 : 1828800;
	const wsp = ellipse
		? `<wps:wsp><wps:cNvSpPr/><wps:spPr>
<a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
<a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill>
<a:ln w="25400"><a:solidFill><a:srgbClr val="385D8A"/></a:solidFill></a:ln>
</wps:spPr><wps:bodyPr/></wps:wsp>`
		: makeShapeXml(wEmu, hEmu, fields?.box);
	const graphicData = grouped
		? `<a:graphicData uri="${WPG_NS}"><wpg:wgp>
  <wpg:cNvGrpSpPr/>
  <wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/><a:chOff x="0" y="0"/><a:chExt cx="${wEmu}" cy="${hEmu}"/></a:xfrm></wpg:grpSpPr>
  ${wsp}
</wpg:wgp></a:graphicData>`
		: `<a:graphicData uri="${WPS_NS}">${wsp}</a:graphicData>`;

	const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:wps="${WPS_NS}" xmlns:wpg="${WPG_NS}">
  <w:body>
    ${fields?.body ?? ''}
    <w:p>
      <w:r>
        <w:drawing>
          <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>
            <wp:extent cx="${wEmu}" cy="${hEmu}"/>
            <wp:wrapNone/>
            <wp:docPr id="1" name="Shape 1"/>
            <a:graphic>${graphicData}</a:graphic>
          </wp:anchor>
        </w:drawing>
      </w:r>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

	const enc = new TextEncoder();
	return writeZipIncrementalSync(
		null,
		new Map([
			['[Content_Types].xml', enc.encode(CONTENT_TYPES)],
			['_rels/.rels', enc.encode(ROOT_RELS)],
			['word/document.xml', enc.encode(documentXml)],
		]),
	);
}

describe('PDF export of a grouped text box (#565)', () => {
	it('places horizontal group text on the page grid', async () => {
		const { model } = await loadDocx(makeDocxBytes(true));
		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		const text = must(
			page.spans.find((span) => span.text.includes('Big')),
			'group text',
		);
		expect(text.x).toBeCloseTo(79.224, 4);
	});

	it('rounds the scaled rectangle operands in page points after applying the group transform', async () => {
		const { model } = await loadDocx(makeDocxBytes(true));
		const image = must(at(expectParagraph(at(model.blocks, 0)).runs, 0).image, 'group image');
		const group = must(image.shape, 'DrawingML group');
		const child = at(must(group.groupChildren, 'group children'), 0);
		image.widthPx = 400;
		image.heightPx = 200;
		group.groupExtent = { xPx: 0, yPx: 0, widthPx: 100, heightPx: 100 };
		Object.assign(child, { xPx: 5.0497, yPx: 4.5037, widthPx: 23.4567, heightPx: 27.777 });

		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		const rect = must(
			page.rules.find((rule) => rule.kind === 'rect' && rule.filled),
			'group rectangle',
		);
		expect(rect.x0).toBeCloseTo(87.149, 6);
		expect(rect.x1).toBeCloseTo(157.519, 6);
		expect(rect.y0).toBeCloseTo(78.754, 6);
		expect(rect.y1).toBeCloseTo(120.42, 6);
	});

	it('truncates standalone rectangle extents to whole twips before painting in PDF points', async () => {
		const { model } = await loadDocx(makeDocxBytes(false));
		const image = must(at(expectParagraph(at(model.blocks, 0)).runs, 0).image, 'text box');
		image.widthPx = (100.346457 * 4) / 3;
		image.heightPx = (95.244094 * 4) / 3;

		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		const rect = must(
			page.rules.find((rule) => rule.kind === 'rect' && rule.filled),
			'standalone rectangle',
		);
		// Word's point extents for the same sizes in the tdf98987 native PDF.
		expect(rect.x1 - rect.x0).toBeCloseTo(100.3, 6);
		expect(rect.y1 - rect.y0).toBeCloseTo(95.2, 6);
	});

	it('positions a standalone text box’s line on the page device grid', async () => {
		const { model } = await loadDocx(makeDocxBytes(false));
		const image = must(at(expectParagraph(at(model.blocks, 0)).runs, 0).image, 'text box');
		must(image.textBoxContent, 'text box content').insetLeftEmu = 12700;
		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		const first = must(
			page.spans.find((span) => span.text.includes('Big')),
			'text box line',
		);
		// Word places an inset-adjusted line at 73 pt on the nearest page column.
		expect(first.x).toBeCloseTo(72.984, 6);
	});

	it('updates the caption sequence in the box independently of the body', async () => {
		const caption = (label: string, switches: string) =>
			`<w:p><w:r><w:t xml:space="preserve">${label} </w:t></w:r><w:fldSimple w:instr="SEQ Figure ${switches}"><w:r><w:t>77</w:t></w:r></w:fldSimple></w:p>`;
		const { model } = await loadDocx(
			makeDocxBytes(true, {
				body: caption('Body', '\\r 8'),
				box:
					caption('Figure', '\\* ARABIC') +
					caption('Repeated', '\\c') +
					caption('Next', '\\* Roman'),
			}),
		);
		const { bytes } = await exportDocxPdf(model);
		const page = await (await openPdf(bytes)).page(0);
		const text = page.spans.map((span) => span.text).join('');
		expect(text).toContain('Body 8');
		expect(text).toContain('Figure 1');
		expect(text).toContain('Repeated 1');
		expect(text).toContain('Next II');
	});

	it('preserves run formatting and top anchor just like a standalone text box', async () => {
		const groupedModel = (await loadDocx(makeDocxBytes(true))).model;
		const standaloneModel = (await loadDocx(makeDocxBytes(false))).model;

		const groupedPdf = await exportDocxPdf(groupedModel, { now: new Date('2026-12-01T00:00:00Z') });
		const standalonePdf = await exportDocxPdf(standaloneModel, {
			now: new Date('2026-12-01T00:00:00Z'),
		});

		const gPage = await (await openPdf(groupedPdf.bytes)).page(0);
		const sPage = await (await openPdf(standalonePdf.bytes)).page(0);

		const gSpans = gPage.spans.filter((s) => s.text.trim().length > 0);
		const sSpans = sPage.spans.filter((s) => s.text.trim().length > 0);

		expect(gSpans.map((s) => s.text.trim())).toEqual(sSpans.map((s) => s.text.trim()));
		expect(gSpans.length).toBeGreaterThanOrEqual(3);

		for (let i = 0; i < sSpans.length; i++) {
			expect(gSpans[i]!.fontSize).toBeCloseTo(sSpans[i]!.fontSize, 1);
			expect(gSpans[i]!.font.bold).toBe(sSpans[i]!.font.bold);
			expect(gSpans[i]!.font.italic).toBe(sSpans[i]!.font.italic);
			expect(gSpans[i]!.color).toEqual(sSpans[i]!.color);
			expect(gSpans[i]!.y).toBeCloseTo(sSpans[i]!.y, 1);
		}

		// Explicitly check the three runs' sizes and top anchor (shape top is at 72 pt, height 144 pt).
		const big = gSpans.find((s) => s.text.includes('Big'))!;
		const small = gSpans.find((s) => s.text.includes('Small'))!;
		const yellow = gSpans.find((s) => s.text.includes('Yellow'))!;
		expect(big.fontSize).toBeCloseTo(18, 1);
		expect(big.font.bold).toBe(true);
		expect(small.fontSize).toBeCloseTo(8, 1);
		expect(small.font.bold).toBe(false);
		expect(yellow.fontSize).toBeCloseTo(12, 1);
		expect(yellow.font.italic).toBe(true);
		expect(yellow.color.toLowerCase()).toBe('#ffff00');
		// Top-anchored near 72 pt (not vertically centred around 72 + 72 = 144 pt).
		expect(big.y).toBeLessThan(110);
	});
});

it('exports a grouped ellipse with the page-space contours and separate stroke of Word PDF', async () => {
	const { model } = await loadDocx(makeDocxBytes(true, true));
	const { bytes } = await exportDocxPdf(model);
	const { paths = [] } = await (await openPdf(bytes)).page(0);
	expect(paths).toHaveLength(2);
	const [fill, stroke] = paths;
	expect(fill).toMatchObject({ evenOdd: true, fill: '#4f81bd' });
	expect(stroke).toMatchObject({ stroke: '#385d8a', lineWidth: expect.closeTo(2, 6) });
	expect(fill!.segments).toEqual(stroke!.segments);
	const [left, upperLeft] = fill!.segments;
	if (upperLeft?.op !== 'C' || left?.op !== 'M') throw new Error('Expected an ellipse contour');
	expect(left.x).toBeCloseTo(72, 3);
	expect(left.y).toBeCloseTo(91.87, 3);
	expect(upperLeft.x).toBeCloseTo(93.37, 3);
	expect(upperLeft.y).toBeCloseTo(72, 3);
});

it('uses the floating table drawing origin for an inline group', async () => {
	const { model } = await loadDocx(makeDocxBytes(true, true));
	const paragraph = expectParagraph(model.blocks[0]);
	const image = must(paragraph.runs[0]?.image, 'inline group');
	image.anchored = false;
	image.inlineEffectExtentPx = { left: 0.2, top: 0.4, right: 0, bottom: 0 };
	model.blocks = [
		{
			type: 'table',
			id: 'table',
			floating: {
				horizontalAnchor: 'page',
				verticalAnchor: 'page',
				xTwips: signedTwips(196),
				yTwips: signedTwips(553),
			},
			widthTwips: twips(2400),
			cellMargins: { left: twips(0), right: twips(0), top: twips(0), bottom: twips(0) },
			rows: [[{ paragraphs: [paragraph] }]],
		},
	];
	const { bytes } = await exportDocxPdf(model);
	const page = await (await openPdf(bytes)).page(0);
	const shape = must(
		page.paths?.find((path) => path.fill === '#4f81bd'),
		'group path',
	);
	expect(shape.x0).toBeCloseTo(9.9, 3);
	expect(shape.y0).toBeCloseTo(27.9, 3);
});
