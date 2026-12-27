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
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { paintBlock } from './pdf-blocks';
import type { DocxPdfPictures } from './pdf-pictures';
import { cssRgba, DocxPdfText } from './pdf-text';
import { paintRunShadow, TextRecorder } from './pdf-text-recorder';

export { TextRecorder, type RecordedRun } from './pdf-text-recorder';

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
	return paintRunShadow(page, recorder.runs, shadow, text.report);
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
		this.plain = true;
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
