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

interface PieOptions {
	width?: number;
	height?: number;
	rotation?: number;
	leaderLines?: boolean;
	leaderStyle?: 'crimson';
	labels?: 'offset' | 'zero' | 'bestFit' | 'none';
}

async function exportedPie(tilt: number, manual: boolean, options: PieOptions = {}) {
	const {
		width = 463.5,
		height = 126.75,
		rotation = 0,
		leaderLines = true,
		leaderStyle,
		labels: labelMode = 'offset',
	} = options;
	const zip = new JSZip();
	const layout = manual
		? '<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.125"/><c:y val="0.239"/><c:w val="0.348"/><c:h val="0.528"/></c:manualLayout></c:layout>'
		: '<c:layout/>';
	const offsets = [0.039, -0.039]
		.map(
			(x, i) =>
				`<c:dLbl><c:idx val="${i}"/><c:layout><c:manualLayout><c:x val="${labelMode === 'offset' ? x : 0}"/><c:y val="0"/></c:manualLayout></c:layout><c:dLblPos val="bestFit"/><c:showPercent val="1"/></c:dLbl>`,
		)
		.join('');
	const leaderShape =
		leaderStyle === 'crimson'
			? '<c:leaderLines><c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="D01A42"/></a:solidFill></a:ln></c:spPr></c:leaderLines>'
			: '';
	const labels =
		labelMode === 'none'
			? ''
			: `<c:dLbls>${labelMode === 'bestFit' ? '' : offsets}<c:dLblPos val="bestFit"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showLeaderLines val="${leaderLines ? 1 : 0}"/>${leaderShape}</c:dLbls>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:c="${C}" xmlns:r="${R}"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="${Math.round(width * 12700)}" cy="${Math.round(height * 12700)}"/><wp:docPr id="1" name="Exploded pie"/><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rId1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2160" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/chart" Target="charts/chart1.xml"/></Relationships>`,
	);
	zip.file(
		'word/charts/chart1.xml',
		`<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:autoTitleDeleted val="1"/><c:view3D><c:rotX val="${tilt}"/><c:rotY val="${rotation}"/><c:rAngAx val="0"/></c:view3D><c:plotArea>${layout}<c:pie3DChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:srgbClr val="9999FF"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr><c:explosion val="23"/><c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="993366"/></a:solidFill></c:spPr></c:dPt>${labels}<c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Alpha</c:v></c:pt><c:pt idx="1"><c:v>Beta</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>79</c:v></c:pt><c:pt idx="1"><c:v>21</c:v></c:pt></c:numLit></c:val></c:ser></c:pie3DChart></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`,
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
	// Word 16 draws this wall 14.8 pt tall (0.242 of the drawn radius times cos rotX, issue #884).
	expect(wall!.y1 - manual.face.y1).toBeGreaterThan(11);
	expect(wall!.y1 - manual.face.y1).toBeLessThan(17);
	expect(
		manual.page.paths?.filter(({ fill, stroke }) => !fill && stroke === '#000000'),
	).toHaveLength(2);

	const baseline = await exportedPie(15, true, { labels: 'zero' });
	for (const [label, shift] of [
		['79%', 1],
		['21%', -1],
	] as const) {
		const start = baseline.page.spans.find(({ text }) => text === label);
		const moved = manual.page.spans.find(({ text }) => text === label);
		expect(moved!.x - start!.x).toBeCloseTo(shift * 463.5 * 0.039, 0);
	}
});

function paintedWidth({ face, point }: Awaited<ReturnType<typeof exportedPie>>) {
	return Math.max(face.x1, point.x1) - Math.min(face.x0, point.x0);
}

it('reserves space for automatic labels in both wide and narrow 3-D pie charts', async () => {
	const wide = await exportedPie(15, false, { labels: 'none' });
	const wideWithLabels = await exportedPie(15, false, { labels: 'bestFit' });
	const narrow = await exportedPie(15, false, { width: 185, labels: 'none' });
	const narrowWithLabels = await exportedPie(15, false, { width: 185, labels: 'bestFit' });
	// Native Word PDF: ~267.5/227 pt for wide; ~141/121 pt for narrow.
	for (const [bare, labeled, nativeWidth] of [
		[wide, wideWithLabels, 267.5],
		[narrow, narrowWithLabels, 141],
	] as const) {
		expect(Math.abs(paintedWidth(bare) - nativeWidth)).toBeLessThan(12);
		expect(paintedWidth(labeled) / paintedWidth(bare)).toBeGreaterThan(0.83);
		expect(paintedWidth(labeled) / paintedWidth(bare)).toBeLessThan(0.89);
	}
	expect(wide.page.spans.some(({ text }) => text === '79%')).toBe(false);
	expect(wideWithLabels.page.spans.some(({ text }) => text === '79%')).toBe(true);
	expect(paintedWidth(await exportedPie(15, true, { labels: 'none' }))).toBeCloseTo(
		paintedWidth(await exportedPie(15, true, { labels: 'bestFit' })),
		2,
	);
});

it('moves the slices and their data labels together when the Word chart is rotated', async () => {
	const defaultView = await exportedPie(15, false, { labels: 'bestFit' });
	const rotated = await exportedPie(15, false, { rotation: 180, labels: 'bestFit' });
	const x = (pie: typeof defaultView, text: string) =>
		pie.page.spans.find((span) => span.text === text)!.x;
	expect(defaultView.point.x0).toBeLessThan(defaultView.face.x0);
	expect(x(defaultView, '21%')).toBeLessThan(x(defaultView, '79%'));
	expect(rotated.point.x1).toBeGreaterThan(rotated.face.x1);
	expect(x(rotated, '21%')).toBeGreaterThan(x(rotated, '79%'));
});

it('ends each bent leader just outside its dragged Word PDF label at the text baseline', async () => {
	const { page } = await exportedPie(30, true);
	const leaders = page.paths?.filter(({ fill, stroke }) => !fill && stroke === '#000000') ?? [];
	expect(leaders).toHaveLength(2);
	for (const [text, side, leader] of [
		['79%', 1, leaders[0]],
		['21%', -1, leaders[1]],
	] as const) {
		const label = page.spans.find((span) => span.text === text)!;
		const [rim, elbow, end] = leader!.segments;
		expect(leader!.segments.map(({ op }) => op)).toEqual(['M', 'L', 'L']);
		if (!rim || rim.op === 'Z' || !elbow || elbow.op !== 'L' || !end || end.op !== 'L') {
			throw new Error('Expected a two-segment PDF leader');
		}
		const nearEdge = side > 0 ? label.x : label.x + label.width;
		// Word 16 manual tilt 30: a 4.5pt horizontal turn stops 1.6pt from each glyph run.
		expect(side * (end.x - elbow.x)).toBeCloseTo(4.5, 1);
		expect(side * (nearEdge - end.x)).toBeGreaterThan(0.5);
		expect(side * (nearEdge - end.x)).toBeLessThan(3);
		expect(elbow.y).toBeCloseTo(label.y, 1);
		expect(end.y).toBeCloseTo(label.y, 1);
		expect(side * (elbow.x - rim.x)).toBeGreaterThan(0);
	}

	const disabled = await exportedPie(30, true, { leaderLines: false });
	expect(
		disabled.page.paths?.filter(({ fill, stroke }) => !fill && stroke === '#000000'),
	).toHaveLength(0);
	expect(disabled.page.spans.find((span) => span.text === '79%')?.x).toBeCloseTo(
		page.spans.find((span) => span.text === '79%')!.x,
		1,
	);
});

it('uses black one-point Word leaders only when their stroke is not authored', async () => {
	for (const [options, stroke, width, count] of [
		[{}, '#000000', 1, 2],
		[{ leaderStyle: 'crimson' }, '#d01a42', 2.25, 2],
		[{ leaderLines: false }, '#000000', 1, 0],
	] as const) {
		const { page } = await exportedPie(25, true, options);
		const leaders =
			page.paths?.filter(
				({ fill, stroke, segments }) =>
					!fill &&
					stroke !== undefined &&
					segments.length === 3 &&
					segments.every(({ op }) => op === 'M' || op === 'L'),
			) ?? [];

		expect(leaders).toHaveLength(count);
		for (const leader of leaders) {
			expect(leader.stroke).toBe(stroke);
			expect(leader.lineWidth).toBeCloseTo(width, 2);
		}
	}
});
