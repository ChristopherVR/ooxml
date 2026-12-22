import { isEastAsianChar } from '../../text/east-asian';
import type { PptxElement } from '../core/types/elements';
import type { ShapeStyle } from '../core/types/shape-style';
import type { TextStyle } from '../core/types/text';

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

/** What the exporter knows it does not draw of one object, in words for the person exporting. */
export function unpaintedFormatting(element: PptxElement): string[] {
	const found =
		'shapeStyle' in element && element.shapeStyle ? shapeEffects(element.shapeStyle) : [];
	if ((element.type === 'shape' || element.type === 'text') && element.text) {
		const body = element.textStyle;
		found.push(
			(body?.columnCount ?? 1) > 1 && 'Text in columns is drawn as one column.',
			body?.textDirection === 'eaVert' &&
				[...element.text].some(isEastAsianChar) &&
				'Vertical East Asian text is drawn as horizontal text.',
			body?.textDirection === 'mongolianVert' &&
				'Vertical Mongolian text is drawn as horizontal text.',
			body?.textDirection?.startsWith('wordArtVert') && 'Stacked text is drawn as horizontal text.',
			...(body ? textEffects(body) : []),
			...(element.textSegments ?? []).flatMap(({ style, bulletInfo, rubyText }) => [
				...textEffects(style ?? {}),
				(bulletInfo?.imageRelId ?? bulletInfo?.imageDataUrl) && 'Picture bullets are not drawn.',
				rubyText !== undefined && 'Phonetic guides are not drawn.',
			]),
		);
	}
	if (element.type === 'table')
		for (const { cells } of element.tableData?.rows ?? [])
			for (const { style } of cells)
				if (style)
					found.push(
						style.cell3D && '3-D formatting is drawn flat.',
						style.textShadowColor && 'Text shadows are not drawn.',
						drawn(style.textGlowRadius) && 'Text glow is not drawn.',
						style.textDirection?.startsWith('wordArtVert') &&
							'Stacked text is drawn as horizontal text.',
					);
	return [...new Set(found.filter((message) => typeof message === 'string'))];
}
