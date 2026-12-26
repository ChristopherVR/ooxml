/**
 * The drop shadow a table style draws under the whole table, and the effects a table has itself.
 *
 * "Themed Style 1" and "Themed Style 2" reference a theme effect style from
 * `a:tblBg/a:effectRef` (the third one is an outer shadow in every Office
 * theme); PowerPoint paints it on the table's outline, which no cell can show,
 * so it belongs on the `<table>` element (see `tableContainerCss`). The
 * shadow takes the same blur profile as a shape's outer shadow
 * (`effect-profile.ts`).
 *
 * @module render/table-style-shadow
 */
import type {
	ParsedTableStyleEffect,
	ParsedTableStyleEntry,
	PptxThemeColorScheme,
	XmlObject,
} from 'ooxml-core/pptx';

import { parseDrawingColorChoice, parseDrawingColorOpacity } from './drawing-color';
import { getInnerShadowCss, getOuterShadowCss } from './visual-effects';

/**
 * The CSS `box-shadow` of the table style's background effect, or `undefined`
 * when the style has none (or `entry` has not had its theme references
 * resolved, see `resolveTableStyleThemeRefs`).
 */
export function tableStyleShadowCss(entry: ParsedTableStyleEntry | undefined): string | undefined {
	const shadow = entry?.tableBackground?.shadow;
	if (!shadow) {
		return undefined;
	}
	return getOuterShadowCss({
		shadowColor: shadow.color,
		shadowOpacity: shadow.opacity,
		shadowBlur: shadow.blur,
		shadowOffsetX: shadow.offsetX,
		shadowOffsetY: shadow.offsetY,
		// Marks the values as DrawingML's (blur radius, not a CSS blur length).
		outerShadowXml: {},
	});
}

const EMU_PER_PX = 9525;

/**
 * The frame CSS of a table's own `a:effectLst`: its outer, inner, and perspective shadows, and its
 * reflection where the browser has `-webkit-box-reflect` (Firefox draws none). Other effects are
 * kept but not drawn.
 */
export function tableEffectsCss(
	effects: readonly ParsedTableStyleEffect[],
	colorScheme?: PptxThemeColorScheme,
): Record<string, string> {
	const xmlOf = (kind: string) => effects.find((effect) => effect.kind === kind)?.xml;
	const number = (xml: XmlObject, name: string, fallback = 0) => {
		const value = Number(xml[`@_${name}`] ?? fallback);
		return Number.isFinite(value) ? value : fallback;
	};
	const css: Record<string, string> = {};
	const boxShadows: string[] = [];
	const outer = xmlOf('outerShdw') ?? xmlOf('prstShdw');
	if (outer) {
		const boxShadow = getOuterShadowCss({
			shadowColor: parseDrawingColorChoice(outer, { ...colorScheme }) ?? '#000000',
			shadowOpacity: parseDrawingColorOpacity(outer) ?? 1,
			shadowBlur: number(outer, 'blurRad') / EMU_PER_PX,
			shadowDistance: number(outer, 'dist') / EMU_PER_PX,
			shadowAngle: number(outer, 'dir') / 60_000,
			shadowScaleX: number(outer, 'sx', 100_000),
			shadowScaleY: number(outer, 'sy', 100_000),
			outerShadowXml: {},
		});
		if (boxShadow) boxShadows.push(boxShadow);
	}
	const inner = xmlOf('innerShdw');
	if (inner) {
		const distPx = number(inner, 'dist') / EMU_PER_PX;
		const angleRad = ((number(inner, 'dir') / 60_000) * Math.PI) / 180;
		const insetShadow = getInnerShadowCss({
			innerShadowColor: parseDrawingColorChoice(inner, { ...colorScheme }) ?? '#000000',
			innerShadowOpacity: parseDrawingColorOpacity(inner) ?? 1,
			innerShadowBlur: number(inner, 'blurRad') / EMU_PER_PX,
			innerShadowOffsetX: Math.cos(angleRad) * distPx,
			innerShadowOffsetY: Math.sin(angleRad) * distPx,
		});
		if (insetShadow) boxShadows.push(insetShadow);
	}
	if (boxShadows.length > 0) {
		css.boxShadow = boxShadows.join(', ');
	}
	const reflection = xmlOf('reflection');
	if (reflection) {
		const alpha = (name: string, fallback: number) =>
			Math.min(1, Math.max(0, number(reflection, name, fallback) / 100_000)).toFixed(2);
		const end = Math.min(100, Math.max(0, number(reflection, 'endPos', 100_000) / 1000));
		// The mask is laid over the source, so the reflection starts at its bottom edge.
		css.WebkitBoxReflect =
			`below ${Math.max(0, number(reflection, 'dist') / EMU_PER_PX).toFixed(1)}px ` +
			`linear-gradient(to top, rgba(0,0,0,${alpha('stA', 100_000)}), rgba(0,0,0,${alpha('endA', 0)}) ${end}%, transparent ${end}%)`;
	}
	return css;
}
