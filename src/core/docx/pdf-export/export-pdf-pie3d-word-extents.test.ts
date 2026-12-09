// Issue #884: an exploded two-slice 3-D pie with dragged best-fit labels, as authored, without
// its plot area's manual layout, and tilted to 30 degrees. The expected extents and label
// positions were measured from Word 16's PDFs of the same documents (`ExportAsFixedFormat`).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import type { PdfPagePath } from '../../pdf';
import { loadDocx } from '../index';
import { exportDocxPdf } from './index';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';

const LINE = '<a:ln w="12680"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>';
const PLOT_LAYOUT =
	'<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.12479474548440066"/><c:y val="0.2389937106918239"/><c:w val="0.34811165845648606"/><c:h val="0.52830188679245282"/></c:manualLayout></c:layout>';

function label(index: number, x: number, y: number, lines: string[]): string {
	const text = lines.map((line) => `<a:p><a:r><a:t>${line}</a:t></a:r></a:p>`).join('');
	return `<c:dLbl><c:idx val="${index}"/><c:layout><c:manualLayout><c:x val="${x}"/><c:y val="${y}"/></c:manualLayout></c:layout><c:tx><c:rich><a:bodyPr/><a:lstStyle/>${text}</c:rich></c:tx><c:dLblPos val="bestFit"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/></c:dLbl>`;
}

function chartXml(rotX: number, manual: boolean): string {
	const labels = `<c:dLbls>${label(0, 0.038834951456310676, 0, ['Yes', '79%'])}${label(1, -0.038834951456310676, -0.023668639053254437, ['No', '21%'])}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="799" b="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls>`;
	const series = `<c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:srgbClr val="9999FF"/></a:solidFill>${LINE}</c:spPr><c:explosion val="23"/><c:dPt><c:idx val="0"/><c:bubble3D val="0"/></c:dPt><c:dPt><c:idx val="1"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="993366"/></a:solidFill>${LINE}</c:spPr></c:dPt>${labels}<c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>First</c:v></c:pt><c:pt idx="1"><c:v>Second</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1780</c:v></c:pt><c:pt idx="1"><c:v>463</c:v></c:pt></c:numLit></c:val></c:ser>`;
	return `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:autoTitleDeleted val="1"/><c:view3D><c:rotX val="${rotX}"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/></c:view3D><c:plotArea>${manual ? PLOT_LAYOUT : '<c:layout/>'}<c:pie3DChart><c:varyColors val="1"/>${series}</c:pie3DChart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="12680"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:plotArea><c:plotVisOnly val="1"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="799" b="1"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>`;
}

async function exportPie(rotX: number, manual: boolean) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:c="${C}" xmlns:r="${R}"><w:body><w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5886450" cy="1609725"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rId1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/chart" Target="charts/chart1.xml"/></Relationships>`,
	);
	zip.file('word/charts/chart1.xml', chartXml(rotX, manual));
	const { model, media } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { ...(media && { media }) });
	return (await openPdf(bytes)).page(0);
}

/** The painted box of the coloured paths, curves sampled rather than bounded by their controls. */
function paintedExtent(paths: readonly PdfPagePath[]) {
	let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity];
	for (const path of paths) {
		if (!path.fill || path.fill === '#ffffff' || path.fill === '#000000') continue;
		const half = path.stroke ? (path.lineWidth ?? 1) / 2 : 0;
		const add = (x: number, y: number) => {
			[x0, y0, x1, y1] = [
				Math.min(x0, x - half),
				Math.min(y0, y - half),
				Math.max(x1, x + half),
				Math.max(y1, y + half),
			];
		};
		let [px, py] = [0, 0];
		for (const s of path.segments) {
			if (s.op === 'Z') continue;
			if (s.op === 'C') {
				for (let t = 0; t <= 1; t += 1 / 32) {
					const u = 1 - t;
					const bez = (a: number, b: number, c: number, d: number) =>
						u * u * u * a + 3 * u * u * t * b + 3 * u * t * t * c + t * t * t * d;
					add(bez(px, s.x1, s.x2, s.x), bez(py, s.y1, s.y2, s.y));
				}
			} else add(s.x, s.y);
			[px, py] = [s.x, s.y];
		}
	}
	return { x0, y0, x1, y1 };
}

// Word 16: the extent of the pie's coloured pixels (issue #884), and the first line of each label,
// on Word's page, where a line of text above puts the chart's corner at WORD_ORIGIN. The fixture
// leaves that line out, so its chart sits at the 1417 twip page margins.
const WORD_ORIGIN = [70.8, 95.7] as const;
const ORIGIN = [1417 / 20, 1417 / 20] as const;
const shift = (value: number, axis: 0 | 1) => value - WORD_ORIGIN[axis] + ORIGIN[axis];
const WORD = {
	a: {
		rotX: 15,
		manual: true,
		pie: [139.5, 132, 281.5, 185.5],
		yes: [280.3, 185.5],
		no: [126.7, 127.2],
	},
	b: {
		rotX: 15,
		manual: false,
		pie: [193.5, 117, 415.5, 201],
		yes: [400.8, 198.5],
		no: [192.8, 113.4],
	},
	c: {
		rotX: 30,
		manual: true,
		pie: [159.5, 127.5, 260.5, 190],
		yes: [266.1, 192.4],
		no: [140.7, 120.3],
	},
} as const;

describe('3-D pie against Word 16 (issue #884)', () => {
	for (const [name, word] of Object.entries(WORD)) {
		it(`places, sizes and labels document ${name} like Word`, async () => {
			const page = await exportPie(word.rotX, word.manual);
			const pie = paintedExtent(page.paths ?? []);
			// Within 2 pt of Word on every side: the plot layout, the automatic size and the wall.
			const [wx0, wy0, wx1, wy1] = [
				shift(word.pie[0], 0),
				shift(word.pie[1], 1),
				shift(word.pie[2], 0),
				shift(word.pie[3], 1),
			];
			expect(Math.abs(pie.x0 - wx0)).toBeLessThan(2);
			expect(Math.abs(pie.y0 - wy0)).toBeLessThan(2);
			expect(Math.abs(pie.x1 - wx1)).toBeLessThan(2);
			expect(Math.abs(pie.y1 - wy1)).toBeLessThan(2);

			// The series fill and outline paint the point without its own fill.
			const face = page.paths?.find(({ fill }) => fill === '#9999ff');
			expect(face?.stroke).toBe('#000000');
			expect(page.paths?.some(({ fill }) => fill === '#993366')).toBe(true);

			// Dragged best-fit labels sit outside the pie, within 3 pt of Word's, with leaders.
			for (const [text, [x, y]] of [
				['Yes', word.yes],
				['No', word.no],
			] as const) {
				const span = page.spans.find((s) => s.text === text);
				expect(span).toBeDefined();
				expect(Math.abs(span!.x - shift(x, 0))).toBeLessThan(3);
				expect(Math.abs(span!.y - shift(y, 1))).toBeLessThan(3);
			}
			const leaders = page.paths?.filter(({ fill, stroke }) => !fill && stroke === '#000000');
			expect(leaders).toHaveLength(2);
		});
	}
});
