/**
 * WordArt text effects on a text box's laid-out lines, as Print Layout paints them
 * (`paintWordArtEffects`): a 1 px outline (text render mode 2, fill then stroke) and the soft
 * outer shadow. The shadow is blurred from the glyph outlines of the embedded fonts the lines are
 * written in; text in a standard PDF font has no outlines to read, so its shadow is a ring of
 * faint offset copies, marked with an empty `ActualText` so the copies do not extract. DOM-free.
 */
import type { LayoutBlockBox, LayoutFragment, LayoutLine } from '../layout/index';
import type {
	WordArtGlowGeometry,
	WordArtReflectionGeometry,
	WordArtShadowGeometry,
} from '../../drawingml/index';
import { drawBlurredSilhouette, type SilhouettePart } from '../../pdf/write/pdf-blur-mask';
import type { PdfCidFont } from '../../pdf/write/pdf-cid-font';
import { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import { runOutlines } from '../../pdf/write/pdf-glyph-outlines';
import { PdfVectorPage, type PdfTextSpacing } from '../../pdf/write/pdf-vector';
import { paintBlock } from './pdf-blocks';
import type { DocxPdfPictures } from './pdf-pictures';
import { cssRgba, DocxPdfText } from './pdf-text';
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

/**
 * Paints the shadow of the text `blocks` draw (in the current space) beneath them. Returns
 * whether some text had no outlines and was shadowed with copies.
 */
export function paintTextShadow(
	page: PdfVectorPage,
	text: DocxPdfText,
	pictures: DocxPdfPictures,
	blocks: readonly LayoutBlockBox[],
	shadow: WordArtShadowGeometry,
): boolean {
	const recorder = new TextRecorder();
	// Pictures in the lines draw onto the recorder too, where they are dropped.
	const painter = { page: recorder, text, pictures };
	for (const block of blocks) paintBlock(painter, block, 0, 0);
	const color = cssRgba(`#${shadow.color}`) ?? { r: 0, g: 0, b: 0, a: 1 };
	const parts: SilhouettePart[] = [];
	const standard: Extract<RecordedRun, { kind: 'standard' }>[] = [];
	for (const run of recorder.runs) {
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
	text.report.note(SHADOW_NOTE);
	wordArtSoftCopies(page, shadow, (dx, dy) => {
		page.fillColor(color.r, color.g, color.b);
		for (const run of standard)
			page.text(run.font, run.size, run.x + dx, run.y + dy, run.text, run.spacing);
	});
	return true;
}

/**
 * Paints the glow of the text `blocks` draw (in the current space) beneath them.
 */
export function paintTextGlow(
	page: PdfVectorPage,
	text: DocxPdfText,
	pictures: DocxPdfPictures,
	blocks: readonly LayoutBlockBox[],
	glow: WordArtGlowGeometry,
): boolean {
	return paintTextShadow(page, text, pictures, blocks, {
		color: glow.color,
		dx: 0,
		dy: 0,
		blur: glow.radius,
		opacity: glow.opacity,
	});
}

/**
 * Paints a vertically flipped, fading reflection of the text `blocks` draw beneath them.
 * Marked with an empty `ActualText` so reflected text never extracts.
 */
export function paintTextReflection(
	page: PdfVectorPage,
	text: DocxPdfText,
	pictures: DocxPdfPictures,
	blocks: readonly LayoutBlockBox[],
	reflection: WordArtReflectionGeometry,
): void {
	const recorder = new TextRecorder();
	const painter = { page: recorder, text, pictures };
	for (const block of blocks) paintBlock(painter, block, 0, 0);
	if (!recorder.runs.length) return;
	const maxY = Math.max(...recorder.runs.map((run) => run.y));
	const minY = Math.min(...recorder.runs.map((run) => run.y - run.size));
	const span = Math.max(1, maxY - minY);
	const axisY = maxY + reflection.distance / 2;
	const bands = 4;
	page.op('/Span <</ActualText ()>> BDC');
	for (let band = 0; band < bands; band++) {
		const t0 = band / bands;
		const t1 = (band + 1) / bands;
		const alpha =
			reflection.startOpacity + (reflection.endOpacity - reflection.startOpacity) * ((t0 + t1) / 2);
		if (alpha <= 0.005) continue;
		const top = maxY + reflection.distance + t0 * span * Math.abs(reflection.scaleY);
		const height = (t1 - t0) * span * Math.abs(reflection.scaleY);
		page.save();
		page.rect(-1e5, top, 2e5, height + 0.5);
		page.op('W n');
		page.alpha(alpha);
		page.concat([1, 0, 0, reflection.scaleY, 0, axisY * (1 - reflection.scaleY)]);
		for (const run of recorder.runs) {
			if (run.kind === 'embedded')
				page.embeddedText(run.font, run.size, run.x, run.y, run.text, run.spacing);
			else page.text(run.font, run.size, run.x, run.y, run.text, run.spacing);
		}
		page.restore();
	}
	page.endMarked();
}

/** Text drawn with an outline: fill, then a stroke of `width` in `color` (render mode 2). */
export class DocxPdfOutlineText extends DocxPdfText {
	constructor(
		base: DocxPdfText,
		readonly outline: { color: string; width: number },
	) {
		super(base.fonts, base.measurer, base.report, base.compatibility);
		this.leaders = base.leaders;
		this.origin = base.origin;
	}
	override draw(
		page: PdfVectorPage,
		fragment: LayoutFragment,
		x: number,
		line: LayoutLine,
		lineTop: number,
		gapPx = 0,
	): void {
		const color = cssRgba(`#${this.outline.color}`);
		if (!color) {
			super.draw(page, fragment, x, line, lineTop, gapPx);
			return;
		}
		page.save();
		page.strokeColor(color.r, color.g, color.b);
		page.lineStyle(this.outline.width, 0, 0);
		// Text state is part of the graphics state, so the restore puts mode 0 back.
		page.op('2 Tr');
		super.draw(page, fragment, x, line, lineTop, gapPx);
		page.restore();
	}
}
