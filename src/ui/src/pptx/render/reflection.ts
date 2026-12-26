/**
 * `a:reflection` as a copy of its object: the wrapper style of a second, inert node that a binding
 * draws over the first one and paints with the same content.
 *
 * Where the copy goes and how it fades is one rule with the SVG and PDF exports, measured in
 * PowerPoint (`editor/render/effect-placement` of the core). `-webkit-box-reflect` is not used:
 * Firefox does not have it, and it knows neither scale, skew, fade direction nor fixed point.
 * `maskImage` needs its prefix in older Safari.
 *
 * A text run has the same attributes under other names ({@link getTextReflectionWrapperStyle}).
 *
 * @module render/reflection
 */
import type { ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import {
	hasReflection,
	reflectionCss,
	textReflectionStyle,
} from 'ooxml-core/pptx/editor/render/effect-placement';
import type { EffectFrame, ReflectionCss } from 'ooxml-core/pptx/editor/render/effect-placement';

/** Ready-to-apply CSS for the node that holds the copy. */
export interface ReflectionWrapperStyle extends ReflectionCss {
	position: 'absolute';
	left: string;
	top: string;
	width: string;
	height: string;
	WebkitMaskImage: string;
	pointerEvents: 'none';
}

/**
 * The wrapper style of a shape's, picture's or group's reflection, or `undefined` without one.
 * `frame` is the element itself: a reflection with `rotWithShape="0"` stays below it as it turns.
 */
export function getReflectionWrapperStyle(
	style: ShapeStyle | undefined,
	frame?: EffectFrame,
): ReflectionWrapperStyle | undefined {
	if (!style || !hasReflection(style)) {
		return undefined;
	}
	const css = reflectionCss(style, frame);
	return {
		position: 'absolute',
		left: '0',
		top: '0',
		width: '100%',
		height: '100%',
		...css,
		WebkitMaskImage: css.maskImage,
		pointerEvents: 'none',
	};
}

/** {@link getReflectionWrapperStyle} for a run of text of `size` pixels. */
export const getTextReflectionWrapperStyle = (
	style: TextStyle | undefined,
	size: number,
): ReflectionWrapperStyle | undefined =>
	getReflectionWrapperStyle(textReflectionStyle(style, size));
