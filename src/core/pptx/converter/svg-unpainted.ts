import { isEastAsianChar } from '../../text/east-asian';
import type { PptxElement } from '../core/types/elements';
import type { ShapeStyle } from '../core/types/shape-style';
import type { TextSegment, TextStyle } from '../core/types/text';
import { hasTextPicture } from './svg-text-picture';

/**
 * `missing`: content the file lacks, shows as a stand-in or cannot be read as authored.
 * `approximated`: the content is there and looks different, such as a shape without its glow.
 */
export type SvgWarningKind = 'missing' | 'approximated';

const RUBY = 'Phonetic guides are not drawn.';
const VERTICAL_EAST_ASIAN = 'Vertical East Asian text is drawn as horizontal text.';
const VERTICAL_MONGOLIAN = 'Vertical Mongolian text is drawn as horizontal text.';
const STACKED = 'Stacked text is drawn as horizontal text.';
const MISSING: ReadonlySet<string> = new Set([
	RUBY,
	VERTICAL_EAST_ASIAN,
	VERTICAL_MONGOLIAN,
	STACKED,
]);

const drawn = (value: number | undefined) => value !== undefined && value !== 0;

function shapeEffects(style: ShapeStyle): (string | false | undefined)[] {
	return [
		(style.scene3d ?? style.shape3d) && '3-D formatting is drawn flat.',
		(style.dagDuotone ?? style.dagFillOverlayColor ?? style.shapeFillOverlayColor) &&
			'Effect overlays are not drawn.',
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
			body?.textDirection === 'eaVert' &&
				[...(element.text ?? '')].some(isEastAsianChar) &&
				VERTICAL_EAST_ASIAN,
			body?.textDirection === 'mongolianVert' && VERTICAL_MONGOLIAN,
			body?.textDirection?.startsWith('wordArtVert') && STACKED,
			// The fill of the text is on its runs when it has any.
			...(body ? textEffects(body, !element.textSegments?.length) : []),
			...segmentEffects(element.textSegments),
		);
	}
	if (element.type === 'table')
		for (const { cells } of element.tableData?.rows ?? [])
			for (const { style, textSegments } of cells) {
				found.push(...segmentEffects(textSegments));
				if (style)
					found.push(
						style.cell3D && '3-D formatting is drawn flat.',
						style.textDirection?.startsWith('wordArtVert') && STACKED,
					);
			}
	return [...new Set(found.filter((message) => typeof message === 'string'))].map((message) => ({
		message,
		kind: MISSING.has(message) ? 'missing' : 'approximated',
	}));
}
