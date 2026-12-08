import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { exportDocxPdf } from './index';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';

async function exportedPie(tilt: number, manual: boolean, moved = true) {
	const zip = new JSZip();
	const layout = manual
		? '<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.125"/><c:y val="0.239"/><c:w val="0.348"/><c:h val="0.528"/></c:manualLayout></c:layout>'
		: '<c:layout/>';
	const labels = [0.039, -0.039]
		.map(
			(x, i) =>
				`<c:dLbl><c:idx val="${i}"/><c:layout><c:manualLayout><c:x val="${moved ? x : 0}"/><c:y val="0"/></c:manualLayout></c:layout><c:dLblPos val="bestFit"/><c:showPercent val="1"/></c:dLbl>`,
		)
		.join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:c="${C}" xmlns:r="${R}"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="5886450" cy="1609725"/><wp:docPr id="1" name="Exploded pie"/><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rId1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2160" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/chart" Target="charts/chart1.xml"/></Relationships>`,
	);
	zip.file(
		'word/charts/chart1.xml',
		`<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:autoTitleDeleted val="1"/><c:view3D><c:rotX val="${tilt}"/><c:rAngAx val="0"/></c:view3D><c:plotArea>${layout}<c:pie3DChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:srgbClr val="9999FF"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr><c:explosion val="23"/><c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="993366"/></a:solidFill></c:spPr></c:dPt><c:dLbls>${labels}<c:dLblPos val="bestFit"/><c:showPercent val="1"/><c:showLeaderLines val="1"/></c:dLbls><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Alpha</c:v></c:pt><c:pt idx="1"><c:v>Beta</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>79</c:v></c:pt><c:pt idx="1"><c:v>21</c:v></c:pt></c:numLit></c:val></c:ser></c:pie3DChart></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`,
	);
	const { model, media } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes, report } = await exportDocxPdf(model, { ...(media && { media }) });
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(bytes)).page(0);
	const face = page.paths?.find(({ fill }) => fill === '#9999ff');
	const point = page.paths?.find(({ fill }) => fill === '#993366');
	expect(face).toBeDefined();
	expect(point).toBeDefined();
	expect(face!.stroke).toBe('#000000');
	expect(point!.stroke).toBe('#000000');
	expect(face!.lineWidth).toBeCloseTo(1, 1);
	return { face: face!, point: point!, page };
}

it('prints a shallow styled 3-D pie in its authored plot with independent label offsets', async () => {
	const manual = await exportedPie(15, true);
	const auto = await exportedPie(15, false);
	const raised = await exportedPie(30, true);
	// Word 16's manual 15° top face on the same independently authored 463.5pt chart
	// occupies the left plot box, while the automatic version is over 200pt wide.
	expect(manual.face.x0).toBeLessThan(160);
	expect(manual.face.x1 - manual.face.x0).toBeGreaterThan(125);
	expect(manual.face.x1 - manual.face.x0).toBeLessThan(165);
	expect(auto.face.x1 - auto.face.x0).toBeGreaterThan(200);
	expect(raised.face.x1 - raised.face.x0).toBeLessThan(manual.face.x1 - manual.face.x0);
	const wall = manual.page.paths?.find(({ fill }) => fill === '#6262a3');
	expect(wall).toBeDefined();
	expect(wall!.y1 - manual.face.y1).toBeGreaterThan(2);
	expect(wall!.y1 - manual.face.y1).toBeLessThan(12);
	expect(manual.page.paths?.filter(({ stroke }) => stroke === '#94a3b8')).toHaveLength(2);

	const baseline = await exportedPie(15, true, false);
	for (const [label, shift] of [
		['79%', 1],
		['21%', -1],
	] as const) {
		const start = baseline.page.spans.find(({ text }) => text === label);
		const moved = manual.page.spans.find(({ text }) => text === label);
		expect(moved!.x - start!.x).toBeCloseTo(shift * 463.5 * 0.039, 0);
	}
});
