import { buildXml } from '../xml/index';
import { appendSvg, createSvg, setSvgAttributes } from './svg-elements';
import { WARP_PATH_GENERATORS } from './text-warp-path';
import { WORD_ART_FONT, type WordArtStyle } from './word-art';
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
	return [
		...(glow ? [`0px 0px ${glow.radius}px #${glow.color}${alphaHex(glow.opacity)}`] : []),
		...(shadow
			? [
					`${shadow.dx}px ${shadow.dy}px ${shadow.blur}px #${shadow.color}${alphaHex(shadow.opacity)}`,
				]
			: []),
	];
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
	/** `false` for text that does not wrap at the text rectangle's width (`wrap="none"`). */
	wrap?: boolean;
}

/** Renders a shared SVG preview. Native saves carry the preset and adjustment guides. */
export function renderWordArtSvg(options: WordArtSvgOptions): string {
	const { width, height, x = 0, y = 0 } = options;
	if (![x, y].every(Number.isFinite)) return '';
	const layout = wordArtLayout(options);
	if (!layout) return '';
	const id = options.id.replace(/[^A-Za-z0-9_-]/g, '_');
	const { gradient, fill, outline, size } = layout;
	const gradientId = `${id}-gradient`;
	const svg = createSvg();
	setSvgAttributes(svg, {
		x,
		y,
		width,
		height,
		viewBox: `0 0 ${width} ${height}`,
		'data-word-art-transform': layout.preset ?? 'textNoShape',
	});
	// What the glyph envelope (`word-art-envelope.ts` in ooxml-ui) needs to bend this text itself.
	if (layout.preset) {
		const { style, insets, fontPx, wrap } = options;
		setSvgAttributes(svg, {
			'data-word-art-envelope': JSON.stringify({ warp: style.warp, insets, fontPx, wrap }),
		});
	}
	if (gradient) {
		const angle = (gradient.angle / 10800000) * Math.PI;
		const dx = Math.cos(angle) / 2;
		const dy = Math.sin(angle) / 2;
		const paint = appendSvg(appendSvg(svg, 'defs'), 'linearGradient', {
			id: gradientId,
			x1: 0.5 - dx,
			y1: 0.5 - dy,
			x2: 0.5 + dx,
			y2: 0.5 + dy,
		});
		for (const stop of gradient.stops)
			appendSvg(paint, 'stop', { offset: stop.offset, 'stop-color': `#${stop.color}` });
	}
	const group = appendSvg(svg, 'g', {
		'text-anchor': 'middle',
		'font-family': `${WORD_ART_FONT}, sans-serif`,
		'font-size': size,
		'font-weight': 'bold',
		fill: gradient ? `url(#${gradientId})` : `#${fill}`,
	});
	if (outline) {
		setSvgAttributes(group, {
			stroke: `#${outline.color}`,
			'stroke-width': outline.width,
			'paint-order': 'stroke fill',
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
