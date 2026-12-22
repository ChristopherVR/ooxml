import { buildXml } from '../xml/index';
import { appendSvg, createSvg, setSvgAttributes } from './svg-elements';
import { WARP_PATH_GENERATORS } from './text-warp-path';
import { readWarpAdjustments } from './warp-adjustments';
import { WORD_ART_FONT, type WordArtStyle } from './word-art';
import { wordArtGlowGeometry, wordArtLayout, wordArtShadowGeometry } from './word-art-layout';

export function wordArtTransforms(): string[] {
	return ['textNoShape', ...Object.keys(WARP_PATH_GENERATORS)];
}

/** The same outer shadow (and glow, if any) in the style picker, worksheet drawing and document. */
export function wordArtCssShadow(style: WordArtStyle, scale = 1): string | undefined {
	const parts: string[] = [];
	const glow = wordArtGlowGeometry(style, scale);
	if (glow) {
		const alpha = Math.round(glow.opacity * 255)
			.toString(16)
			.padStart(2, '0');
		parts.push(`0px 0px ${glow.radius}px #${glow.color}${alpha}`);
	}
	const shadow = wordArtShadowGeometry(style, scale);
	if (shadow) {
		const alpha = Math.round(shadow.opacity * 255)
			.toString(16)
			.padStart(2, '0');
		parts.push(`${shadow.dx}px ${shadow.dy}px ${shadow.blur}px #${shadow.color}${alpha}`);
	}
	return parts.length ? parts.join(' ') : undefined;
}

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
		const [adjust1, adjust2] = readWarpAdjustments(options.style.warp);
		const { left, top, right, bottom } = options.insets ?? { left: 0, top: 0, right: 0, bottom: 0 };
		setSvgAttributes(svg, {
			'data-word-art-adjust': `${adjust1 ?? ''} ${adjust2 ?? ''}`,
			'data-word-art-insets': [left, top, right, bottom].join(' '),
			'data-word-art-font': options.fontPx,
			'data-word-art-wrap': options.wrap === false ? 'none' : 'square',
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
	const filters: string[] = [];
	if (layout.glow) {
		const alpha = Math.round(layout.glow.opacity * 255)
			.toString(16)
			.padStart(2, '0');
		filters.push(`drop-shadow(0px 0px ${layout.glow.radius}px #${layout.glow.color}${alpha})`);
	}
	if (layout.shadow) {
		const alpha = Math.round(layout.shadow.opacity * 255)
			.toString(16)
			.padStart(2, '0');
		filters.push(
			`drop-shadow(${layout.shadow.dx}px ${layout.shadow.dy}px ${layout.shadow.blur}px #${layout.shadow.color}${alpha})`,
		);
	}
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
