import type { InlineImage, TextBoxContent } from '../inline-model';
import type { ShapeSpec } from '../shape-model';
import {
	drawingShapeSvg,
	shapeAppearance,
	shapeDefaultTextColor,
	shapeUsesGradient,
} from '../shape-svg';
import type { ThemeCatalog } from '../theme-model';
import type { LayoutObject } from './input';
import type { TextBoxLayout, TextBoxLayouts } from './text-box-layout';
import type { TextMeasurer } from './measure';
import { resolveWordArtTheme } from '../../drawingml/word-art-theme';
import { diagramColorTheme } from '../diagram-theme';
import { rotateDelta } from '../../geometry/element-transform';

/** One child text box inside a `wpg:wgp` group, positioned in the group's output pixel space. */
export interface GroupTextBoxPaint {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	textBox: TextBoxContent;
	layout: TextBoxLayout;
	textColor: string;
	rotation?: number;
}

function collectGroupTextBoxes(
	spec: ShapeSpec,
	widthPx: number,
	heightPx: number,
	originX: number,
	originY: number,
	theme: ThemeCatalog | undefined,
	textBoxes: TextBoxLayouts,
	out: GroupTextBoxPaint[],
	parentTurn = 0,
	parentFlipH = false,
	parentFlipV = false,
): void {
	if (!spec.groupChildren?.length) return;
	const extent = spec.groupExtent ?? { xPx: 0, yPx: 0, widthPx, heightPx };
	const sx = extent.widthPx > 0 ? widthPx / extent.widthPx : 1;
	const sy = extent.heightPx > 0 ? heightPx / extent.heightPx : 1;
	const turn = parentTurn + (parentFlipH !== parentFlipV ? -1 : 1) * (spec.rotation ?? 0);
	const flipH = parentFlipH !== !!spec.flipH;
	const flipV = parentFlipV !== !!spec.flipV;
	for (const child of spec.groupChildren) {
		const childW = Math.max(0.01, child.widthPx * sx);
		const childH = Math.max(0.01, child.heightPx * sy);
		// The shape SVG turns each group around its own centre. Move the
		// text frame's centre with it without mirroring the glyphs.
		const dx = (child.xPx - extent.xPx) * sx + (childW - widthPx) / 2;
		const dy = (child.yPx - extent.yPx) * sy + (childH - heightPx) / 2;
		const centre = rotateDelta(flipH ? -dx : dx, flipV ? -dy : dy, -turn);
		const childX = originX + centre.x + (widthPx - childW) / 2;
		const childY = originY + centre.y + (heightPx - childH) / 2;
		if (!Number.isFinite(Math.hypot(childX, childY, childW, childH))) continue;
		if (child.shape?.groupChildren?.length) {
			collectGroupTextBoxes(
				child.shape,
				childW,
				childH,
				childX,
				childY,
				theme,
				textBoxes,
				out,
				turn,
				flipH,
				flipV,
			);
			continue;
		}
		if (!child.textBoxContent) continue;
		const layout = textBoxes.layout({
			shape: child.shape,
			textBoxContent: child.textBoxContent,
			widthPx: childW,
			heightPx: childH,
		});
		if (!layout) continue;
		const rotation = (turn + (flipH !== flipV ? -1 : 1) * (child.shape.rotation ?? 0)) % 360;
		out.push({
			xPx: childX,
			yPx: childY,
			widthPx: childW,
			heightPx: childH,
			textBox: themedWordArt(child.textBoxContent, theme),
			layout,
			textColor: shapeDefaultTextColor(child.shape, theme),
			...(rotation ? { rotation } : {}),
		});
	}
}

function stripLaidOutGroupText(spec: ShapeSpec): ShapeSpec {
	if (!spec.groupChildren?.length) return spec;
	return {
		...spec,
		groupChildren: spec.groupChildren.map((child) => {
			if (child.shape?.groupChildren?.length) {
				return { ...child, shape: stripLaidOutGroupText(child.shape) };
			}
			if (!child.textBoxContent) return child;
			const { text: _text, ...geometry } = child.shape;
			return { ...child, shape: geometry };
		}),
	};
}

/** The text box with its WordArt gradient in the document theme's colours, ready to paint. */
function themedWordArt(content: TextBoxContent, theme: ThemeCatalog | undefined): TextBoxContent {
	if (!content.wordArt) return content;
	const wordArt = resolveWordArtTheme(content.wordArt, diagramColorTheme(theme));
	return wordArt === content.wordArt ? content : { ...content, wordArt };
}

/**
 * A drawing shape as the views paint it: its geometry as SVG (drawn like a chart) and, for a text
 * box, its paragraphs with the colour they take where their runs set none (`shapeDefaultTextColor`,
 * the colour the shape's own text is drawn in). With `textBoxes`, the paragraphs are laid out by
 * the page engine, and a shape that autofit or `wrap="none"` resizes is drawn, and sized, as laid
 * out. Nothing when it cannot be drawn.
 */
export function shapePaint(
	image: Pick<InlineImage, 'shape' | 'textBoxContent' | 'widthPx' | 'heightPx'>,
	theme?: ThemeCatalog,
	textBoxes?: TextBoxLayouts,
	idPrefix?: string,
	shortDateFormat?: string,
	chartMeasurer?: TextMeasurer,
): Pick<LayoutObject, 'chart' | 'textBox' | 'textBoxLayout' | 'groupTextBoxes'> &
	Partial<Pick<LayoutObject, 'widthPx' | 'heightPx'>> {
	const layout = image.shape && image.textBoxContent ? textBoxes?.layout(image) : undefined;
	const size = layout ? { widthPx: layout.widthPx, heightPx: layout.heightPx } : {};
	const groupTextBoxes: GroupTextBoxPaint[] = [];
	if (image.shape?.groupChildren?.length && textBoxes) {
		collectGroupTextBoxes(
			image.shape,
			image.widthPx,
			image.heightPx,
			0,
			0,
			theme,
			textBoxes,
			groupTextBoxes,
		);
	}
	const shapeForSvg =
		groupTextBoxes.length && image.shape ? stripLaidOutGroupText(image.shape) : image.shape;
	const svg = drawingShapeSvg(
		{ ...image, ...(shapeForSvg ? { shape: shapeForSvg } : {}), ...size },
		theme,
		idPrefix,
		shortDateFormat,
		chartMeasurer,
	);
	if (!svg || !image.shape) return {};
	const spec = image.shape;
	const kind =
		spec.preset === 'rect'
			? 'rect'
			: (spec.preset === 'line' || spec.preset === 'straightConnector1') &&
				  ((image.widthPx === 0 && image.heightPx > 0) ||
						(image.heightPx === 0 && image.widthPx > 0))
				? 'line'
				: undefined;
	const solid =
		kind &&
		!spec.vmlPaths &&
		!shapeUsesGradient(spec, theme) &&
		!spec.customGeometryXml &&
		!spec.groupChildren?.length &&
		!spec.rotation &&
		!spec.flipH &&
		!spec.flipV &&
		!spec.effectRef &&
		!spec.effects?.effects.length &&
		(image.textBoxContent || !spec.text?.some(Boolean))
			? shapeAppearance(spec, theme)
			: undefined;
	const pageShape: NonNullable<LayoutObject['chart']>['pageShape'] =
		kind && solid && !solid.dash
			? { ...solid, kind, ...(spec.legacyVml ? { legacyVml: true } : {}) }
			: undefined;
	if (!image.textBoxContent) {
		return {
			chart: {
				svg,
				label: 'Shape',
				shape: true,
				...(spec.groupChildren?.length ? { groupShape: true } : {}),
				...(spec.lockedCanvas ? { lockedCanvas: true } : {}),
				...(spec.rotation ? { rotation: spec.rotation } : {}),
				...(pageShape ? { pageShape } : {}),
			},
			...(groupTextBoxes.length ? { groupTextBoxes } : {}),
		};
	}
	const textColor = shapeDefaultTextColor(image.shape, theme);
	return {
		chart: {
			svg,
			label: 'Shape',
			shape: true,
			textColor,
			rotation: spec.rotation,
			...(pageShape ? { pageShape } : {}),
		},
		textBox: themedWordArt(image.textBoxContent, theme),
		...(layout && { textBoxLayout: layout, ...size }),
		...(groupTextBoxes.length ? { groupTextBoxes } : {}),
	};
}
