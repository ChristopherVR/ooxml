/**
 * A text box with a `prstTxWarp` (WordArt that Print Layout does not draw as its own WordArt
 * style), drawn as Word 16 saves it as PDF: the text is laid out unwarped in the box (wrapped at
 * the shape's width less its insets, the box grown by `spAutoFit`), and then the whole block, its
 * ink bounding box, is bent between the preset's top and bottom paths across the text rectangle
 * (`createEnvelopeWarp`, the mapping the PowerPoint UI draws warped text with). Measured with
 * Word 16 (Save as PDF): two wrapped lines of a `textSlantUp` box share one envelope, the second
 * line's ink reaching both side insets and the block's ink filling the text rectangle's height.
 *
 * Glyphs in an embedded font are drawn as their outlines, bent; a standard PDF font has no
 * outlines, so each of its letters is placed by the warp's local slope and scale instead. The
 * caller writes the laid-out text invisibly over them, as Word does, so it still selects. DOM-free.
 */
import type { LayoutBlockBox } from '../layout/index';
import type { DrawingTextWarp } from '../../drawingml/index';
import { createEnvelopeWarp, type EnvelopeWarp } from '../../drawingml/text-warp';
import { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import { pdfTextWidth } from '../../pdf/write/pdf-fonts';
import { glyphSegments, placeGlyphs, runOutlines } from '../../pdf/write/pdf-glyph-outlines';
import { pathOperators, type PathSegment } from '../../pdf/write/pdf-path';
import { pathBounds } from '../../pdf/write/pdf-svg-gradient';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { paintBlock } from './pdf-blocks';
import type { DocxPdfPictures } from './pdf-pictures';
import { DocxPdfText } from './pdf-text';
import { TextRecorder, type RecordedRun } from './pdf-text-effects';

/** A standard font's letter cell for the ink box: Helvetica's ascender and descender. */
const STANDARD_ASCENT = 0.718;
const STANDARD_DESCENT = 0.207;

type Bounds = [number, number, number, number];

/** The adjustments of a warp's `a:avLst` (`adj` or `adj1`, and `adj2`), as `val` numbers. */
export function warpAdjustments(warp: DrawingTextWarp): [number | undefined, number | undefined] {
	const value = (...names: string[]) => {
		const formula = warp.guides?.find((guide) => names.includes(guide.name))?.formula;
		const match = /^val\s+(-?\d+(?:\.\d+)?)$/u.exec(formula?.trim() ?? '');
		return match ? Number(match[1]) : undefined;
	};
	return [value('adj', 'adj1'), value('adj2')];
}

/** One run's straight outlines (embedded font) or letter cells (standard font). */
interface Prepared {
	run: RecordedRun;
	bounds: Bounds | undefined;
}

function standardAdvances(run: Extract<RecordedRun, { kind: 'standard' }>): number[] {
	const scale = (run.spacing.scale ?? 100) / 100;
	return Array.from(run.text, (char) => {
		const word = char === ' ' ? (run.spacing.word ?? 0) : 0;
		return (pdfTextWidth(char, run.font) * run.size + (run.spacing.character ?? 0) + word) * scale;
	});
}

function prepare(run: RecordedRun): Prepared {
	if (!run.text.trim()) return { run, bounds: undefined };
	if (run.kind === 'embedded') {
		if (!(run.font instanceof PdfEmbeddedFont)) return { run, bounds: undefined };
		const box = pathBounds(runOutlines(run.font, run.size, run.x, run.y, run.text, run.spacing));
		return { run, bounds: box && [box[0], box[1], box[0] + box[2], box[1] + box[3]] };
	}
	const width = standardAdvances(run).reduce((sum, advance) => sum + advance, 0);
	return {
		run,
		bounds: [
			run.x,
			run.y - STANDARD_ASCENT * run.size,
			run.x + width,
			run.y + STANDARD_DESCENT * run.size,
		],
	};
}

function union(boxes: readonly (Bounds | undefined)[]): Bounds | undefined {
	let out: Bounds | undefined;
	for (const box of boxes) {
		if (!box) continue;
		out = out
			? [
					Math.min(out[0], box[0]),
					Math.min(out[1], box[1]),
					Math.max(out[2], box[2]),
					Math.max(out[3], box[3]),
				]
			: [...box];
	}
	return out;
}

/** An embedded run's glyph outlines bent by `warp`. */
function bentOutlines(run: RecordedRun, font: PdfEmbeddedFont, warp: EnvelopeWarp): PathSegment[] {
	const skew = run.spacing.skew ?? 0;
	const scale = (run.spacing.scale ?? 100) / 100;
	const map = (u: number, v: number): [number, number] => {
		const point = warp.map(run.x + u - skew * v, run.y + v);
		return [point.x, point.y];
	};
	return placeGlyphs(font, run.size, run.text, run.spacing).flatMap((placed) =>
		glyphSegments(font, placed.glyph, run.size, placed.x, map, { scale, bend: true }),
	);
}

/** A standard run's letters, each set by the warp's slope and scale at its middle. */
function placedLetters(
	page: PdfVectorPage,
	run: Extract<RecordedRun, { kind: 'standard' }>,
	warp: EnvelopeWarp,
): void {
	const advances = standardAdvances(run);
	const step = Math.max(0.01, run.size / 20);
	let x = run.x;
	Array.from(run.text).forEach((char, index) => {
		const advance = advances[index] ?? 0;
		const middle = x + advance / 2;
		x += advance;
		if (!char.trim()) return;
		const centre = warp.map(middle, run.y);
		const right = warp.map(middle + step, run.y);
		const left = warp.map(middle - step, run.y);
		const below = warp.map(middle, run.y + step);
		const above = warp.map(middle, run.y - step);
		const along = [(right.x - left.x) / (2 * step), (right.y - left.y) / (2 * step)] as const;
		const down = [(below.x - above.x) / (2 * step), (below.y - above.y) / (2 * step)] as const;
		page.save();
		page.concat([
			along[0],
			along[1],
			down[0],
			down[1],
			centre.x - (along[0] * advance) / 2,
			centre.y - (along[1] * advance) / 2,
		]);
		page.text(run.font, run.size, 0, 0, char, {
			...(run.spacing.scale !== undefined ? { scale: run.spacing.scale } : {}),
		});
		page.restore();
	});
}

/**
 * Draws the text `blocks` lay out (in the current space, the text rectangle's top left at the
 * origin) bent by `warp` across a `width` x `height` text rectangle. Returns false, drawing
 * nothing, when the preset has no envelope this mapping draws (the arch family and the clipped
 * rings); the caller then draws the lines straight.
 */
export function paintWarpedText(
	page: PdfVectorPage,
	text: DocxPdfText,
	pictures: DocxPdfPictures,
	blocks: readonly LayoutBlockBox[],
	textWarp: DrawingTextWarp,
	width: number,
	height: number,
): boolean {
	const recorder = new TextRecorder();
	const painter = { page: recorder, text, pictures };
	for (const block of blocks) paintBlock(painter, block, 0, 0);
	const prepared = recorder.runs.map(prepare);
	const ink = union(prepared.map((item) => item.bounds));
	// Only spaces: nothing to bend, and the invisible text is all there is.
	if (!ink) return true;
	const [adj, adj2] = warpAdjustments(textWarp);
	const warp = createEnvelopeWarp(textWarp.preset, width, height, adj, adj2, {
		left: ink[0],
		top: ink[1],
		right: ink[2],
		bottom: ink[3],
	});
	if (!warp || warp.clip) return false;
	for (const { run, bounds } of prepared) {
		if (!bounds) continue;
		page.save();
		page.fillColor(run.fill[0], run.fill[1], run.fill[2]);
		if (run.kind === 'standard') placedLetters(page, run, warp);
		else if (run.font instanceof PdfEmbeddedFont) {
			for (const op of pathOperators(bentOutlines(run, run.font, warp))) page.op(op);
			page.op('f');
		}
		page.restore();
	}
	return true;
}

/**
 * Laid-out text written invisibly over the warped drawing of it, as Word does: render mode 3, and
 * no opacity, so a synthetic bold's stroke (mode 2) stays hidden too.
 */
export class DocxPdfInvisibleText extends DocxPdfText {
	constructor(base: DocxPdfText) {
		super(base.fonts, base.measurer, base.report, base.compatibility);
		this.leaders = base.leaders;
		this.origin = base.origin;
	}
	override draw(...args: Parameters<DocxPdfText['draw']>): void {
		const [page] = args;
		page.save();
		page.alpha(0);
		page.op('3 Tr');
		super.draw(...args);
		page.restore();
	}
}
