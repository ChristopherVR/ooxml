import type { PptxElement } from '../core/types/elements';
import type { ShapeStyle } from '../core/types/shape-style';
import type { TextSegment, TextStyle } from '../core/types/text';
import { effectPaintGraphOf } from '../core/utils/effect-dag-paint';
import { hasTextPicture } from './svg-text-picture';
import { usesSvgVerticalText } from './svg-text-runs';

/**
 * `missing`: content the file lacks, shows as a stand-in or cannot be read as authored.
 * `approximated`: the content is there and looks different, such as a shape without its glow.
 */
export type SvgWarningKind = 'missing' | 'approximated';

// `a:ruby` is not in the format, and PowerPoint 16 refuses a file that has it, so there is no
// drawing of it to follow.
const RUBY = 'Phonetic guides are not drawn.';
const VERTICAL_WORDART = 'WordArt with vertical text is drawn as horizontal WordArt.';
const MISSING: ReadonlySet<string> = new Set([RUBY]);

const drawn = (value: number | undefined) => value !== undefined && value !== 0;

function shapeEffects(style: ShapeStyle): (string | false | undefined)[] {
	return [
		(style.scene3d ?? style.shape3d) && '3-D formatting is drawn flat.',
		(style.dagDuotone ?? style.dagFillOverlayColor ?? style.shapeFillOverlayColor) &&
			'Effect overlays are not drawn.',
		effectPaintGraphOf(style) && 'Combined effects are drawn as one list of effects.',
		style.lineAlignment === 'in' &&
			drawn(style.strokeWidth) &&
			'Lines inside the edge of a shape are drawn on it.',
	];
}

/** The effects that the export draws only around shapes, pictures and lines. */
function outerEffects(style: ShapeStyle): (string | false | undefined)[] {
	return [
		style.shadowColor &&
			style.shadowOpacity !== 0 &&
			'Shadows of this kind of object are not drawn.',
		drawn(style.glowRadius) && style.glowColor !== undefined && 'Glow is not drawn.',
		drawn(style.softEdgeRadius) && 'Soft edges are not drawn.',
		(drawn(style.reflectionStartOpacity) || drawn(style.reflectionEndPosition)) &&
			'Reflections are not drawn.',
	];
}

function textEffects(style: TextStyle, painted = true): (string | false | undefined)[] {
	return [
		style.text3d && '3-D text is drawn flat.',
		painted &&
			(style.textFillBlipXml || style.textFillBlipUrl) &&
			!hasTextPicture(style) &&
			'Some picture text fills are drawn as a plain colour.',
		(drawn(style.textAlphaModFix) ||
			drawn(style.textAlphaMod) ||
			drawn(style.textHslHue) ||
			drawn(style.textHslSaturation) ||
			drawn(style.textHslLuminance) ||
			style.textClrChangeFrom ||
			style.textDuotone) &&
			'Colour effects of text are not drawn.',
	];
}

function segmentEffects(segments: readonly TextSegment[] | undefined) {
	return (segments ?? []).flatMap(({ style, rubyText }) => [
		...textEffects(style ?? {}),
		rubyText !== undefined && RUBY,
	]);
}

/** The objects that are drawn with their shadows, glow, soft edges and reflections. */
const DRAWN_EFFECTS = new Set<PptxElement['type']>([
	'shape',
	'text',
	'connector',
	'image',
	'picture',
]);

/** What the exporter knows it does not draw of one object, in words for the person exporting. */
export function unpaintedFormatting(
	element: PptxElement,
): { message: string; kind: SvgWarningKind }[] {
	const found =
		'shapeStyle' in element && element.shapeStyle ? shapeEffects(element.shapeStyle) : [];
	if (!DRAWN_EFFECTS.has(element.type) && 'shapeStyle' in element && element.shapeStyle)
		found.push(...outerEffects(element.shapeStyle));
	const hasText = (segments: readonly TextSegment[] | undefined) =>
		segments?.some(({ text, fieldType }) => Boolean(text.trim() || fieldType)) === true;
	// A field can be the only text, and its value is not in `text` until it is drawn.
	if (
		(element.type === 'shape' || element.type === 'text') &&
		(element.text || hasText(element.textSegments))
	) {
		const body = element.textStyle;
		found.push(
			body?.textWarpPreset && usesSvgVerticalText(body.textDirection) && VERTICAL_WORDART,
			// The fill of the text is on its runs when it has any.
			...(body ? textEffects(body, !element.textSegments?.length) : []),
			...segmentEffects(element.textSegments),
		);
	}
	if (element.type === 'table')
		for (const { cells } of element.tableData?.rows ?? [])
			for (const { style, textSegments } of cells) {
				found.push(...segmentEffects(textSegments));
				found.push(style?.cell3D && '3-D formatting is drawn flat.');
			}
	return [...new Set(found.filter((message) => typeof message === 'string'))].map((message) => ({
		message,
		kind: MISSING.has(message) ? 'missing' : 'approximated',
	}));
}
