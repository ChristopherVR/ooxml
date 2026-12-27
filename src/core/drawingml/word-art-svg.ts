import { buildXml, type XmlElement } from '../xml/index';
import { appendSvg, createSvg, setSvgAttributes } from './svg-elements';
import { WARP_PATH_GENERATORS } from './text-warp-path';
import { WORD_ART_FONT, type WordArtStyle } from './word-art';
import { wordArtGradientRadii, type WordArtGradientPaint } from './word-art-gradient';
import { wordArtGlowGeometry, wordArtLayout, wordArtShadowGeometry } from './word-art-layout';

export function wordArtTransforms(): string[] {
	return ['textNoShape', ...Object.keys(WARP_PATH_GENERATORS)];
}

const alphaHex = (opacity: number) =>
	Math.round(opacity * 255)
		.toString(16)
		.padStart(2, '0');

/** The glow and outer shadow as CSS shadow values, the glow first. */
function shadowValues(style: WordArtStyle, scale?: number): string[] {
	const glow = wordArtGlowGeometry(style, scale);
	const shadow = wordArtShadowGeometry(style, scale);
	return [glow && { dx: 0, dy: 0, blur: glow.radius, ...glow }, shadow].flatMap((item) =>
		item
			? [`${item.dx}px ${item.dy}px ${item.blur}px #${item.color}${alphaHex(item.opacity)}`]
			: [],
	);
}

/** The same outer shadow (and glow, if any) in the style picker, worksheet drawing and document. */
export const wordArtCssShadow = (style: WordArtStyle, scale = 1): string | undefined =>
	shadowValues(style, scale).join(', ') || undefined;

export interface WordArtSvgOptions {
	id: string;
	style: WordArtStyle;
	lines: readonly string[];
	width: number;
	height: number;
	fontPx: number;
	x?: number;
	y?: number;
	scale?: number;
	/** The text rectangle's distance from the box edges in px, for the glyph envelope. */
	insets?: { left: number; top: number; right: number; bottom: number };
	/** The font of WordArt made elsewhere; bold Arial without it. */
	font?: { family: string; bold: boolean; italic: boolean };
	/** The width of its outline in px, which is then drawn over the letters. */
	outlinePx?: number;
	/** `false` for text that does not wrap at the text rectangle's width (`wrap="none"`). */
	wrap?: boolean;
}

/**
 * Adds `gradient` to the definitions of `svg`, for text whose box is `aspect` times as wide as high.
 */
export function appendWordArtGradient(
	svg: XmlElement,
	id: string,
	{ angle, stops, center }: WordArtGradientPaint,
	aspect: number,
): void {
	const turn = (angle / 10800000) * Math.PI;
	const [dx, dy] = [Math.cos(turn) / 2, Math.sin(turn) / 2];
	const defs = appendSvg(svg, 'defs');
	let paint: XmlElement;
	if (center) {
		const { rx, ry } = wordArtGradientRadii(center, aspect);
		paint = appendSvg(defs, 'radialGradient', {
			id,
			...{ cx: 0, cy: 0, r: 1 },
			gradientTransform: `translate(${center.x} ${center.y}) scale(${rx} ${ry})`,
		});
	} else
		paint = appendSvg(defs, 'linearGradient', {
			id,
			...{ x1: 0.5 - dx, y1: 0.5 - dy, x2: 0.5 + dx, y2: 0.5 + dy },
		});
	for (const { offset, color, opacity } of stops)
		appendSvg(paint, 'stop', {
			offset,
			'stop-color': `#${color}`,
			...(opacity !== undefined && { 'stop-opacity': opacity }),
		});
}

/** Renders a shared SVG preview. Native saves carry the preset and adjustment guides. */
export function renderWordArtSvg(options: WordArtSvgOptions): string {
	const { width, height, x = 0, y = 0, insets, fontPx, wrap, font } = options;
	if (![x, y].every(Number.isFinite)) return '';
	const layout = wordArtLayout(options);
	if (!layout) return '';
	const id = options.id.replace(/[^A-Za-z0-9_-]/g, '_');
	const { gradient, fill, outline, size } = layout;
	const gradientId = `${id}-gradient`;
	const svg = createSvg();
	// `data-word-art-envelope` is what `word-art-envelope.ts` in ooxml-ui needs to bend the letters.
	setSvgAttributes(svg, {
		x,
		y,
		width,
		height,
		viewBox: `0 0 ${width} ${height}`,
		'data-word-art-transform': layout.preset ?? 'textNoShape',
		...(layout.preset && {
			'data-word-art-envelope': JSON.stringify({
				warp: options.style.warp,
				insets,
				fontPx,
				wrap,
				font,
			}),
		}),
	});
	if (gradient) appendWordArtGradient(svg, gradientId, gradient, layout.aspect);
	const group = appendSvg(svg, 'g', {
		'text-anchor': 'middle',
		'font-family': font?.family ?? `${WORD_ART_FONT}, sans-serif`,
		'font-size': size,
		...(font?.bold !== false && { 'font-weight': 'bold' }),
		...(font?.italic && { 'font-style': 'italic' }),
		fill: gradient ? `url(#${gradientId})` : `#${fill}`,
		...(layout.opacity < 1 && { 'fill-opacity': layout.opacity }),
	});
	if (outline) {
		setSvgAttributes(group, {
			stroke: `#${outline.color}`,
			'stroke-width': options.outlinePx ?? outline.width,
			// Office's own outline lies over the letters.
			...(options.outlinePx === undefined && { 'paint-order': 'stroke fill' }),
		});
	}
	const filters = shadowValues(options.style, options.scale).map(
		(value) => `drop-shadow(${value})`,
	);
	if (filters.length) group.setAttribute('style', `filter:${filters.join(' ')}`);
	layout.lines.forEach((line, index) => {
		if (line.kind === 'straight') {
			appendSvg(group, 'text', { x: line.x, y: line.y }).textContent = line.text;
			return;
		}
		const pathId = `${id}-${index}`;
		const warped = appendSvg(group, 'g', {
			transform: `translate(${line.offsetX} ${line.offsetY})`,
		});
		appendSvg(appendSvg(warped, 'defs'), 'path', { id: pathId, d: line.path });
		appendSvg(appendSvg(warped, 'text'), 'textPath', {
			href: `#${pathId}`,
			startOffset: '50%',
		}).textContent = line.text;
	});
	return buildXml(svg);
}
