import type { VisioShape, VisioStyle } from '../model';
import { visioHidesMembers } from '../visibility';
import {
	visioRenderedGradientStopCount,
	type VisioGradientStopCounter,
} from '../native-gradient-stops';
import { inspectForeignVectorResource } from './foreign-vector-budget';
import { visioGradientInstances } from './gradient-details';

/**
 * The most bytes the outlines of a shape take, with the gradients and hatch they are painted with.
 * `stopCounter` counts the colors sampled for a gradient once for all outlines that share them.
 */
export function visioOutlineSvgBytes(
	style: VisioStyle,
	outlines: readonly { path: string }[],
	stopCounter?: VisioGradientStopCounter,
): number {
	let bytes = 0;
	for (const { path } of outlines)
		bytes += 4096 + path.length * 6 + style.lineColor.length * 24 + style.fill.length * 6;
	for (const gradient of [style.fillGradient, style.lineGradient]) {
		if (!gradient) continue;
		const instances = visioGradientInstances(gradient);
		const sampled = stopCounter
			? stopCounter.addSampled(gradient)
			: instances * (visioRenderedGradientStopCount(gradient) - gradient.stops.length);
		let stops = 0;
		for (const stop of gradient.stops) stops += 256 + stop.color.length * 6;
		bytes += instances * (1024 + stops) + sampled * (256 + 7 * 6);
	}
	if (style.fillPattern) bytes += 1536 + 4 * Math.ceil(style.fillPattern.bytes.byteLength / 3);
	return bytes;
}

/**
 * The most bytes one shape can take in a page's SVG, without its members and custom patterns. An
 * upper bound that allocates nothing. `images` holds the pictures counted already, which are written
 * once, and `fontLength` gives the length of the font list painted for a family.
 */
export function visioShapeSvgBytes(
	shape: VisioShape,
	images: Map<Uint8Array, Set<string>>,
	fontLength: (family: string) => number,
	stopCounter?: VisioGradientStopCounter,
): number {
	// A group its layers hide still places the members that show.
	if (shape.hidden) return visioHidesMembers(shape) ? 0 : 1024 + shape.name.length * 6;
	const { style, text } = shape;
	let bytes = 1024 + ((text.hidden ? '' : text.plainText) || shape.name).length * 6;
	if (shape.kind === 'group' && shape.groupDisplayMode === 0) return bytes;
	bytes += visioOutlineSvgBytes(style, shape.geometry, stopCounter);
	if (shape.oleObject && !shape.image && !shape.foreignVector) bytes += 1536;
	bytes += (shape.pictureClip?.length ?? 0) * 6;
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
	const runs = text.runs.length
		? text.runs
		: [{ text: text.plainText, fontFamily: text.fontFamily, color: text.color }];
	// Every character could be wrapped separately. Repeating long font/style values must be bounded.
	let characters = 0;
	for (const run of runs) {
		characters += run.text.length;
		// The painted font-family is the substitute list, not the bare family.
		bytes += run.text.length * (512 + fontLength(run.fontFamily) * 6 + run.color.length * 6);
	}
	const lineCount = Math.min(5000, characters + (text.paragraphs?.length ?? 1));
	bytes += lineCount * (640 + (text.backgroundColor ? 512 + text.backgroundColor.length * 6 : 0));
	for (const { bullet } of text.paragraphs ?? [])
		if (bullet)
			bytes += 512 + (bullet.text.length + fontLength(bullet.fontFamily) + text.color.length) * 6;
	return bytes;
}
