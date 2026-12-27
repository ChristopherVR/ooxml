// Text runs kept as they were drawn, and the soft shadow of such runs. Apart from the text effects
// that use the text writer, which itself shadows its runs with this. DOM-free.
import type { WordArtShadowGeometry } from '../../drawingml/index';
import { drawBlurredSilhouette, type SilhouettePart } from '../../pdf/write/pdf-blur-mask';
import type { PdfCidFont } from '../../pdf/write/pdf-cid-font';
import { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import { runOutlines } from '../../pdf/write/pdf-glyph-outlines';
import { PdfVectorPage, type PdfTextSpacing } from '../../pdf/write/pdf-vector';
import { cssRgba } from './pdf-css-color';
import type { DocxPdfReportBuilder } from './pdf-report';
import { wordArtSoftCopies } from './pdf-soft-copies';

const SHADOW_NOTE =
	'Text shadows in a standard PDF font are drawn as faint offset copies, since the font has no outlines to blur; supply the font file for a blurred shadow.';

/** A run of text as it was drawn, with the fill colour (DeviceRGB) set when it was. */
export type RecordedRun = (
	| { kind: 'embedded'; font: PdfCidFont }
	| { kind: 'standard'; font: string }
) & {
	size: number;
	x: number;
	y: number;
	text: string;
	spacing: PdfTextSpacing;
	fill: readonly [number, number, number];
};

/** A page that keeps the text runs drawn on it, for painting their shadows or warping them. */
export class TextRecorder extends PdfVectorPage {
	readonly runs: RecordedRun[] = [];
	#fill: readonly [number, number, number] = [0, 0, 0];
	readonly #saved: (readonly [number, number, number])[] = [];
	constructor() {
		super(1, 1);
	}
	override op(operator: string): void {
		if (operator === 'q') this.#saved.push(this.#fill);
		else if (operator === 'Q') this.#fill = this.#saved.pop() ?? this.#fill;
	}
	override fillColor(r: number, g: number, b: number): void {
		this.#fill = [r, g, b];
	}
	override text(
		font: string,
		size: number,
		x: number,
		y: number,
		text: string,
		spacing: PdfTextSpacing = {},
	): void {
		this.runs.push({ kind: 'standard', font, size, x, y, text, spacing, fill: this.#fill });
	}
	override embeddedText(
		font: PdfCidFont,
		size: number,
		x: number,
		y: number,
		text: string,
		spacing: PdfTextSpacing = {},
	): void {
		this.runs.push({ kind: 'embedded', font, size, x, y, text, spacing, fill: this.#fill });
	}
}

/** Paints the shadow of `runs` (in the current space). Whether some were shadowed with copies. */
export function paintRunShadow(
	page: PdfVectorPage,
	runs: readonly RecordedRun[],
	shadow: WordArtShadowGeometry,
	report: DocxPdfReportBuilder,
): boolean {
	const color = cssRgba(`#${shadow.color}`) ?? { r: 0, g: 0, b: 0, a: 1 };
	const parts: SilhouettePart[] = [];
	const standard: Extract<RecordedRun, { kind: 'standard' }>[] = [];
	for (const run of runs) {
		if (run.kind === 'standard') {
			if (run.text.trim()) standard.push(run);
		} else if (run.font instanceof PdfEmbeddedFont)
			parts.push({
				segments: runOutlines(run.font, run.size, run.x, run.y, run.text, run.spacing),
				fill: 'nonzero',
				matrix: [1, 0, 0, 1, shadow.dx, shadow.dy],
			});
	}
	if (parts.length) drawBlurredSilhouette(page, parts, shadow.blur / 2, color, shadow.opacity);
	if (!standard.length) return false;
	report.note(SHADOW_NOTE);
	wordArtSoftCopies(page, shadow, (dx, dy) => {
		page.fillColor(color.r, color.g, color.b);
		for (const run of standard)
			page.text(run.font, run.size, run.x + dx, run.y + dy, run.text, run.spacing);
	});
	return true;
}
