import { isEastAsianChar } from '../../text/east-asian';
import type { PptxElement } from '../core/types/elements';
import type { ShapeStyle } from '../core/types/shape-style';
import type { TextSegment, TextStyle } from '../core/types/text';

const drawn = (value: number | undefined) => value !== undefined && value !== 0;

function shapeEffects(style: ShapeStyle): (string | false | undefined)[] {
	return [
		drawn(style.glowRadius) && style.glowColor !== undefined && 'Glow is not drawn.',
		drawn(style.softEdgeRadius) && 'Soft edges are not drawn.',
		style.innerShadowColor !== undefined &&
			style.innerShadowOpacity !== 0 &&
			'Inner shadows are not drawn.',
		(drawn(style.reflectionStartOpacity) || drawn(style.reflectionEndPosition)) &&
			'Reflections are not drawn.',
		drawn(style.blurRadius) && 'Blur is not drawn.',
		(style.scene3d ?? style.shape3d) && '3-D formatting is drawn flat.',
		style.compoundLine && style.compoundLine !== 'sng' && 'Compound lines are drawn as one line.',
		(style.dagDuotone ?? style.dagFillOverlayColor ?? style.shapeFillOverlayColor) &&
			'Effect overlays are not drawn.',
	];
}

function textEffects(style: TextStyle): (string | false | undefined)[] {
	return [
		(style.textShadowColor ?? style.textInnerShadowColor ?? style.textPresetShadowName) &&
			'Text shadows are not drawn.',
		drawn(style.textGlowRadius) && 'Text glow is not drawn.',
		style.textReflection && 'Text reflections are not drawn.',
		style.text3d && '3-D text is drawn flat.',
		(style.textFillPattern ?? style.textFillBlipXml) &&
			'Pattern and picture text fills are drawn as a plain colour.',
	];
}

function segmentEffects(segments: readonly TextSegment[] | undefined) {
	return (segments ?? []).flatMap(({ style, bulletInfo, rubyText }) => [
		...textEffects(style ?? {}),
		(bulletInfo?.imageRelId ?? bulletInfo?.imageDataUrl) && 'Picture bullets are not drawn.',
		rubyText !== undefined && 'Phonetic guides are not drawn.',
	]);
}

/** What the exporter knows it does not draw of one object, in words for the person exporting. */
export function unpaintedFormatting(element: PptxElement): string[] {
	const found =
		'shapeStyle' in element && element.shapeStyle ? shapeEffects(element.shapeStyle) : [];
	if (
		element.type === 'connector' &&
		element.shapeStyle?.shadowColor &&
		element.shapeStyle.shadowOpacity !== 0
	)
		found.push('Shadows of lines are not drawn.');
	const hasText = (segments: readonly TextSegment[] | undefined) =>
		segments?.some(({ text, fieldType }) => Boolean(text.trim() || fieldType)) === true;
	// A field can be the only text, and its value is not in `text` until it is drawn.
	if (
		(element.type === 'shape' || element.type === 'text') &&
		(element.text || hasText(element.textSegments))
	) {
		const body = element.textStyle;
		found.push(
			(body?.columnCount ?? 1) > 1 && 'Text in columns is drawn as one column.',
			body?.textDirection === 'eaVert' &&
				[...(element.text ?? '')].some(isEastAsianChar) &&
				'Vertical East Asian text is drawn as horizontal text.',
			body?.textDirection === 'mongolianVert' &&
				'Vertical Mongolian text is drawn as horizontal text.',
			body?.textDirection?.startsWith('wordArtVert') && 'Stacked text is drawn as horizontal text.',
			...(body ? textEffects(body) : []),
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
						style.textShadowColor && 'Text shadows are not drawn.',
						drawn(style.textGlowRadius) && 'Text glow is not drawn.',
						style.textDirection?.startsWith('wordArtVert') &&
							'Stacked text is drawn as horizontal text.',
					);
			}
	return [...new Set(found.filter((message) => typeof message === 'string'))];
}
