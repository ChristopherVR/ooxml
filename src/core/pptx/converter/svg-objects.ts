// Its own module: only the exports that draw effects need it, which load it on demand.
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';
import { parseDrawingColorChoice, parseDrawingColorOpacity } from '../core/color/color-utils';
import { PptxShapeEffectStyleExtractor } from '../core/core/builders/PptxShapeEffectStyleExtractor';
import { normalizeTableStyleGuid } from '../core/core/runtime/table-style-entry-parse';
import { writeTableEffectChain } from '../core/core/runtime/table-style-effect-parse';
import type {
	ChartPptxElement,
	GroupPptxElement,
	PptxElement,
	PptxElementWithShapeStyle,
	SmartArtPptxElement,
	TablePptxElement,
} from '../core/types/elements';
import type { PptxData } from '../core/types/presentation';
import type { ShapeStyle } from '../core/types/shape-style';
import type { PptxSmartArtDrawingShape } from '../core/types/smart-art';
import type { PptxTableData } from '../core/types/table';
import { textBodyTurnDegrees } from '../core/utils/text-body-rotation';
import { buildThemeColorMap } from '../core/utils/theme-switching';
import { getBuiltinTableStyle } from 'ooxml-core/pptx/editor/render/table-style-builtins';
import { hasReflection } from 'ooxml-core/pptx/editor/render/effect-placement';
import { drawChartEffects } from './svg-chart-effects';
import { boxThrough } from './svg-effect-frame';
import { svgInkBounds } from './svg-ink-bounds';
import {
	drawObjectEffects,
	isScaledShadow,
	paintForBrowser,
	type EffectHost,
	type EffectPainter,
} from './svg-object-effects';

type ObjectTheme = Pick<PptxData, 'tableStyleMap' | 'themeColorMap' | 'theme'>;

/** What a graphic frame holds. */
const GRAPHIC_FRAMES = new Set(['chart', 'smartArt', 'table', 'ole']);
const PX_PER_POINT = EMU_PER_POINT / EMU_PER_PIXEL;
/** Arrow heads and mitred corners reach past the box, and so do the ends of a turned text. */
const outsetOf = (el: PptxElementWithShapeStyle) =>
	5 * Math.max(0, el.shapeStyle?.strokeWidth ?? 1) +
	(textBodyTurnDegrees(el) ? Math.hypot(el.width, el.height) / 2 : 0);

const hasEffects = (style: ShapeStyle | undefined): style is ShapeStyle =>
	Boolean(
		style &&
		(style.shadowColor ||
			style.shadows?.length ||
			style.innerShadowColor ||
			style.glowColor ||
			style.softEdgeRadius ||
			style.blurRadius ||
			hasReflection(style)),
	);

/** The effects of a table: its own, or else those of its style's background. */
function tableEffectStyle(table: PptxTableData, theme: ObjectTheme): ShapeStyle | undefined {
	if (table.tableEffects) {
		const colors =
			theme.themeColorMap ??
			(theme.theme?.colorScheme && buildThemeColorMap(theme.theme.colorScheme));
		const reader = new PptxShapeEffectStyleExtractor({
			emuPerPx: EMU_PER_PIXEL,
			parseColor: (node) => parseDrawingColorChoice(node, colors),
			extractColorOpacity: parseDrawingColorOpacity,
			ensureArray: () => [],
		});
		const node = { 'a:effectLst': writeTableEffectChain(table.tableEffects) };
		return {
			...reader.extractShadowStyle(node),
			...reader.extractInnerShadowStyle(node),
			...reader.extractGlowStyle(node),
			...reader.extractSoftEdgeStyle(node),
			...reader.extractReflectionStyle(node),
			...reader.extractBlurStyle(node),
			// Marks the lengths as those of the format.
			outerShadowXml: {},
		};
	}
	const id = table.tableStyleId;
	if (!id) return undefined;
	const entry =
		theme.tableStyleMap?.[id] ??
		theme.tableStyleMap?.[normalizeTableStyleGuid(id)] ??
		getBuiltinTableStyle(id);
	const index = entry?.tableBackground?.effectRef?.idx ?? 0;
	const { shadowColor, shadowBlur, shadowOffsetX, shadowOffsetY, shadowOpacity } =
		theme.theme?.formatScheme?.effectStyles[index - 1] ?? {};
	return shadowColor
		? {
				shadowColor,
				shadowBlur,
				shadowOffsetX,
				shadowOffsetY,
				shadowOpacity,
				outerShadowXml: {},
			}
		: undefined;
}

/** The effects of a chart, which are those of its chart area. */
function chartEffectStyle({ chartData }: ChartPptxElement): ShapeStyle | undefined {
	const format = chartData?.elementFormats?.chartArea;
	const effects = format && !format.reset ? format.effects : undefined;
	if (!effects) return undefined;
	const { shadow, glow, softEdge } = effects;
	const opacity = (transparency = 0) => 1 - transparency / 100;
	return {
		...(shadow && {
			shadowColor: shadow.color,
			shadowOpacity: opacity(shadow.transparency),
			shadowBlur: shadow.blur * PX_PER_POINT,
			shadowDistance: shadow.distance * PX_PER_POINT,
			shadowAngle: shadow.angle,
			shadowScaleX: shadow.scaleX,
			shadowScaleY: shadow.scaleY,
			shadowSkewX: shadow.skewX,
			shadowSkewY: shadow.skewY,
			shadowAlignment: shadow.alignment as ShapeStyle['shadowAlignment'],
			outerShadowXml: {},
		}),
		...(glow && {
			glowColor: glow.color,
			glowOpacity: opacity(glow.transparency),
			glowRadius: glow.radius * PX_PER_POINT,
		}),
		...(softEdge && { softEdgeRadius: softEdge * PX_PER_POINT }),
	};
}

/** The effects of an object that has them as a whole; shapes and pictures have their own style. */
export function objectEffectStyle(el: PptxElement, theme: ObjectTheme): ShapeStyle | undefined {
	switch (el.type) {
		case 'group':
			return el.groupEffectStyle;
		case 'table':
			return el.tableData && tableEffectStyle(el.tableData, theme);
		case 'chart':
			return chartEffectStyle(el);
		case 'smartArt':
			return el.smartArtData?.chrome?.effects;
		default:
			return undefined;
	}
}

/** Draws the effects of whole objects for one export. */
export function svgObjects(
	theme: ObjectTheme,
	painter: EffectPainter = paintForBrowser,
	report?: EffectHost['onUnpainted'],
) {
	/** A PDF is drawn without a listener on the exporter; what the effects leave out goes here. */
	const heard = (host: EffectHost) => (report ? { ...host, onUnpainted: report } : host);
	const whole = (body: string, el: GroupPptxElement | SmartArtPptxElement, host: EffectHost) => {
		const style = objectEffectStyle(el, theme);
		return hasEffects(style) ? drawObjectEffects(body, el, style, heard(host), painter) : body;
	};
	return {
		/** Whether an object other than a shape, a picture or a line has effects as a whole. */
		has: (el: PptxElement): boolean =>
			hasEffects(objectEffectStyle(el, theme)) ||
			(el.type === 'chart' && el.chartData?.elementFormats?.chartArea?.moreEffects === true),
		/** `undefined`: nothing but a plain shadow, which the exporter draws itself for a PDF. */
		shape(
			body: string,
			text: string,
			el: PptxElementWithShapeStyle,
			/** Whether the inside is painted; an inner shadow needs something to lie on. */
			filled: boolean,
			host: EffectHost,
		): string | undefined {
			const style = el.shapeStyle;
			if (!style || (painter !== paintForBrowser && isPlain(style))) return undefined;
			return drawObjectEffects(body, el, style, heard(host), painter, {
				filled,
				text,
				outset: outsetOf(el),
			});
		},
		/**
		 * A shape that paints nothing itself gives its effects to its text, on its whole box.
		 * PowerPoint draws no stretched or skewed shadow of such a text.
		 */
		textShape(text: string, el: PptxElementWithShapeStyle, host: EffectHost): string {
			const style = el.shapeStyle;
			if (!style) return text;
			return drawObjectEffects(
				text,
				el,
				isScaledShadow(style) ? { ...style, shadowColor: undefined } : style,
				heard(host),
				painter,
				{
					outset: outsetOf(el),
					ink: (axes) => boxThrough({ x: 0, y: 0, width: el.width, height: el.height }, axes),
				},
			);
		},
		/**
		 * The shapes of a group cast one shadow; `parts` holds the markup of each child. PowerPoint
		 * gives the effects of a group to its shapes only, not to charts and other frames.
		 */
		group(parts: readonly string[], el: GroupPptxElement, host: EffectHost): string {
			const framed = el.children.map(({ type }) => GRAPHIC_FRAMES.has(type));
			const first = framed.indexOf(false);
			if (first < 0) return parts.join('');
			const shapes = parts.filter((_, index) => !framed[index]).join('');
			const above = parts.filter((_, index) => index > first && framed[index]);
			return [...parts.slice(0, first), whole(shapes, el, host), ...above].join('');
		},
		/** Everything in a SmartArt drawing casts one shadow. */
		smartArt: (body: string, el: SmartArtPptxElement, host: EffectHost) => whole(body, el, host),
		/** The fills and borders of a table have its effects; its text lies on them untouched. */
		table(
			body: string,
			text: string,
			el: TablePptxElement,
			height: number,
			host: EffectHost,
		): string {
			const style = objectEffectStyle(el, theme);
			if (!hasEffects(style)) return body + text;
			const frame = { ...el, height };
			const ink: NonNullable<Parameters<typeof drawObjectEffects>[5]>['ink'] = (axes) => {
				// PowerPoint counts the whole width of the outer borders, not the half outside the cells.
				const box = svgInkBounds(body, axes, host.definitions);
				const cells = boxThrough({ x: 0, y: 0, width: el.width, height }, axes);
				if (!box) return cells;
				const [left, top] = [2 * box.x - cells.x, 2 * box.y - cells.y];
				return {
					x: left,
					y: top,
					width: 2 * (box.x + box.width) - cells.x - cells.width - left,
					height: 2 * (box.y + box.height) - cells.y - cells.height - top,
				};
			};
			return (
				drawObjectEffects(body, frame, style, heard(host), painter, { filled: true, ink }) + text
			);
		},
		chart(markup: string, el: ChartPptxElement, host: EffectHost): string {
			const style = objectEffectStyle(el, theme);
			const area = el.chartData?.elementFormats?.chartArea;
			if (area?.moreEffects && !area.reset)
				heard(host).onUnpainted?.(
					'The inner shadow or the reflection of a chart is not drawn.',
					'approximated',
				);
			return hasEffects(style) ? drawChartEffects(markup, el, style, heard(host), painter) : markup;
		},
		/** The outline of one shape of a SmartArt drawing. */
		smartArtShape(body: string, shape: PptxSmartArtDrawingShape, host: EffectHost): string {
			if (shape.text?.trim() && shape.effects && hasReflection(shape.effects))
				heard(host).onUnpainted?.(
					'The text of SmartArt shapes is left out of their reflections.',
					'approximated',
				);
			return hasEffects(shape.effects)
				? drawObjectEffects(body, shape, shape.effects, heard(host), painter, {
						filled: true,
						outset: 5,
					})
				: body;
		},
	};
}

/** Whether an upright shadow is all there is. */
function isPlain(style: ShapeStyle): boolean {
	return !isScaledShadow(style) && !hasEffects({ ...style, shadowColor: undefined });
}

export type SvgObjects = ReturnType<typeof svgObjects>;
