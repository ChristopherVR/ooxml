import type { VisioShape, VisioStyle, VisioTextRun } from '../model';
import { visioHidesMembers } from '../visibility';
import {
	visioRenderedGradientStopCount,
	type VisioGradientStopCounter,
} from '../native-gradient-stops';
import { visioCompoundBudget, visioCompoundPath, type VisioCompoundBudget } from './compound-line';
import { inspectForeignVectorResource } from './foreign-vector-budget';
import { visioGradientInstances } from './gradient-details';

/** How often an outline of a custom pattern is written at most: the effects of its shape repeat it. */
const PATTERN_COPIES = 6;

/**
 * How often the path data of a shape's outlines is written: for each outline, for the area they fill
 * together and for the effects, which draw both again. What the shadow or glow of a group repeats of
 * its members has limits of its own (`effect-budget.ts`).
 */
function pathCopies({ style, geometry }: VisioShape): number {
	const { glow, shadow, bevel, contour, extrusion } = style;
	let copies = 1;
	// The repeats of a pattern are cut to the area, which is there for the pointer as well.
	if (geometry.some(({ pattern }) => pattern?.fill)) copies += 2;
	else if (
		geometry.some(({ path, fill }) => fill && (geometry.length > 1 || path.includes('M', 1)))
	)
		copies++;
	// A glow follows area and line apart, and casts a shadow as well.
	const halo = glow ? 2 : 0;
	copies += halo;
	if (shadow) copies += 2 + halo;
	// The area of a solid, and both edges of its line.
	if (bevel) copies += 4;
	if (contour) copies += 2;
	// Every edge is a side of its own, and a contour draws those again. The back is another area.
	if (extrusion) copies += contour ? 10 : 6;
	return copies;
}

/** Path data has nothing to escape; what a host gives in place of it may. */
const pathBytes = (path: string): number => path.length * (/[^\w .,+-]/.test(path) ? 6 : 1);

/**
 * The most bytes the outlines of a shape take, with the gradients and hatch they are painted with,
 * when their path data is written `copies` times. `stopCounter` counts the colors sampled for a
 * gradient once for all outlines that share them.
 */
export function visioOutlineSvgBytes(
	style: VisioStyle,
	outlines: readonly { path: string }[],
	stopCounter?: VisioGradientStopCounter,
	copies = PATTERN_COPIES,
): number {
	let bytes = 0;
	for (const { path } of outlines)
		bytes += 4096 + pathBytes(path) * copies + style.lineColor.length * 24 + style.fill.length * 6;
	for (const gradient of [style.fillGradient, style.lineGradient]) {
		if (!gradient) continue;
		// Beside a fill gradient a line has mirror images of its own, and its arrowheads another gradient.
		const instances = visioGradientInstances(gradient) * (gradient.inside ? 5 : 1);
		const sampled = stopCounter
			? stopCounter.addSampled(gradient)
			: instances * (visioRenderedGradientStopCount(gradient) - gradient.stops.length);
		let stops = 0;
		for (const stop of gradient.stops) stops += 256 + stop.color.length * 6;
		bytes += instances * (1024 + stops) + sampled * (256 + 7 * 6);
	}
	// A picture of a custom pattern is written once (`visioPatternShapes`).
	if (style.fillPattern)
		bytes +=
			1536 + (style.fillPattern.place ? 0 : 4 * Math.ceil(style.fillPattern.bytes.byteLength / 3));
	return bytes;
}

/**
 * The most bytes one shape can take in a page's SVG, without its members and custom patterns. An
 * estimate that keeps nothing; the export also measures the page itself before it writes it.
 * `images` holds the pictures counted already, which are written once, and `fontLength` gives the
 * length of the font list painted for a family, in characters of up to six bytes each. `pattern`
 * marks one of `visioPatternShapes`.
 */
export function visioShapeSvgBytes(
	shape: VisioShape,
	images: Map<Uint8Array, Set<string>>,
	fontLength: (family: string, fallback?: string) => number,
	stopCounter?: VisioGradientStopCounter,
	pattern = false,
	/** What is left of the limit of a page for compound lines, whose outlines are counted as drawn. */
	strands: VisioCompoundBudget = visioCompoundBudget(),
): number {
	// A group its layers hide still places the members that show.
	if (shape.hidden) return visioHidesMembers(shape) ? 0 : 1024 + shape.name.length * 6;
	const { style, text } = shape;
	const copies = pattern ? PATTERN_COPIES : pathCopies(shape);
	let bytes = 1024 + ((text.hidden ? '' : text.plainText) || shape.name).length * 6;
	if (shape.kind === 'group' && shape.groupDisplayMode === 0) return bytes;
	bytes += visioOutlineSvgBytes(style, shape.geometry, stopCounter, copies);
	// The picture of its bevel, by experience: how well one packs is not known before it is drawn.
	if (style.bevel) bytes += 8192;
	// Its filter, and the references to its text and picture.
	if (style.shadow) bytes += 2048;
	if (style.lineCompound && style.linePattern)
		for (const { path, stroke } of shape.geometry) {
			const outline = stroke && visioCompoundPath(path, style, strands);
			if (outline) bytes += 512 + outline.length * copies;
		}
	if (shape.oleObject && !shape.image && !shape.foreignVector) bytes += 1536;
	bytes += pathBytes(shape.pictureClip ?? '') * copies;
	if (shape.image) {
		bytes += 1536;
		const { image } = shape;
		const types = images.get(image.bytes) ?? new Set<string>();
		if (!types.has(image.mimeType)) {
			bytes += 512 + 4 * Math.ceil(image.bytes.byteLength / 3);
			types.add(image.mimeType);
			images.set(image.bytes, types);
		}
	}
	if (shape.foreignVector)
		bytes += inspectForeignVectorResource(shape.foreignVector.vector).svgBytes;
	if (text.hidden || !text.plainText) return bytes;
	const runs: readonly Pick<
		VisioTextRun,
		'text' | 'fontFamily' | 'fallbackFont' | 'color' | 'fontScale'
	>[] = text.runs.length
		? text.runs
		: [{ text: text.plainText, fontFamily: text.fontFamily, color: text.color }];
	// Every character could be wrapped separately. Repeating long font/style values must be bounded.
	let characters = 0;
	for (const run of runs) {
		characters += run.text.length;
		// The painted font-family is the substitute list, not the bare family.
		const listed = fontLength(run.fontFamily, run.fallbackFont);
		bytes += run.text.length * (512 + listed * 6 + run.color.length * 6);
		// Condensed and expanded letters are drawn in text elements of their own.
		if (run.fontScale)
			bytes +=
				run.text.length *
				(1024 + (fontLength(text.fontFamily, text.fallbackFont) + text.color.length) * 6);
	}
	const lineCount = Math.min(5000, characters + (text.paragraphs?.length ?? 1));
	bytes += lineCount * (640 + (text.backgroundColor ? 512 + text.backgroundColor.length * 6 : 0));
	// A bullet is drawn in its own font, or the text's, and in the colour of its paragraph.
	const colors = runs.reduce(
		(length, run) => Math.max(length, run.color.length),
		text.color.length,
	);
	for (const { bullet } of text.paragraphs ?? [])
		if (bullet)
			bytes +=
				512 +
				(bullet.text.length +
					(bullet.glyph?.text.length ?? 0) +
					fontLength(bullet.fontFamily) +
					fontLength(bullet.glyph?.fontFamily ?? text.fontFamily) +
					colors) *
					6;
	return bytes;
}
