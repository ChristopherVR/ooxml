import {
	createEnvelopeWarp,
	FALLBACK_CAP_HEIGHT_EM,
	fitGlyphEnvelopeAffine,
	hasGlyphEnvelope,
	positionEnvelopeRows,
	type EnvelopeWarp,
	type GlyphFitBox,
} from '../../drawingml/text-warp';
import { officeFontVerticalMetrics } from '../../text/font-metrics/vertical-metrics';
import type { TextSegment, TextStyle } from '../core/types/text';
import { svgAttributes as attrs } from './svg-xml';
import { measureSvgTextRun, svgTextLines, type SvgTextMeasurer } from './svg-text-lines';

interface Options {
	width: number;
	height: number;
	style: TextStyle;
	fontFamily: string;
	fontSize: number;
	measure: SvgTextMeasurer | undefined;
	segments: TextSegment[];
	text: (run: TextSegment, x: number, y: number, advance: number) => string;
	define: (markup: (id: string) => string) => string;
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

/** Use the same measured advances for wrapping, glyph placement and the SVG reader. */
function layout(options: Options) {
	const { width, style, fontSize, fontFamily, measure } = options;
	const available =
		style.textWrap === 'none'
			? Infinity
			: Math.max(1, width - (style.bodyInsetLeft ?? 9.6) - (style.bodyInsetRight ?? 9.6));
	const runs = options.segments.map((run) => ({
		...run,
		style: {
			...run.style,
			bold: run.style.bold ?? style.bold,
			italic: run.style.italic ?? style.italic,
		},
	}));
	const lines = svgTextLines(runs, available, fontSize, fontFamily, measure);
	const rows = lines.map((line) => {
		let descent = 0;
		let width = 0;
		let size = 0;
		const glyphs = line.flatMap((run) => {
			const runSize = run.style.fontSize ?? fontSize;
			size = Math.max(size, runSize);
			// A cap-height box alone would push descenders below the shape.
			if (/[gjpqy]/u.test(run.text))
				descent = Math.max(
					descent,
					runSize * (officeFontVerticalMetrics(run.style.fontFamily ?? fontFamily)?.descent ?? 0.2),
				);
			return Array.from(graphemes.segment(run.text), ({ segment: text }) => {
				const advance = measureSvgTextRun(text, run, fontSize, fontFamily, measure);
				width += advance;
				return { run: { ...run, text }, advance };
			});
		});
		return { glyphs, width, descent, fontSize: size || fontSize };
	});
	return positionEnvelopeRows(rows, style.align);
}

function renderGlyph(
	warp: EnvelopeWarp,
	box: GlyphFitBox,
	text: string,
	options: Options,
	regions: (string | undefined)[],
) {
	const { define, height } = options;
	const splits = warp.clip?.splitsX ?? [];
	let source: string | undefined;
	const use = () => {
		source ??= define((id) => `<g${attrs({ id })}>${text}</g>`);
		return `<use href="#${source}" xlink:href="#${source}"/>`;
	};
	const pieces: string[] = [];
	// Ring halves meet at a discontinuity. Fit each side independently and clip the
	// result in shape space as well as clipping each slice in the glyph's own space.
	for (let i = 0; i <= splits.length; i++) {
		const left = splits[i - 1] ?? -Infinity;
		const right = splits[i] ?? Infinity;
		const x0 = Math.max(box.x0, left),
			x1 = Math.min(box.x1, right);
		if (!(x1 > x0)) continue;
		const fit = fitGlyphEnvelopeAffine(
			warp,
			{ ...box, x0, x1: x1 === right ? x1 - (x1 - x0) * 1e-7 : x1 },
			height,
		);
		if (!fit.slices && !splits.length) return `<g transform="${fit.transform}">${text}</g>`;
		const slices = fit.slices ?? [{ clipX0: left, clipX1: right, transform: fit.transform }];
		// Clip in slide coordinates. Adjacent slices then share the exact same edge
		// even where the two fitted transforms shear the glyph in different directions.
		const margin = box.y1 - box.y0;
		const edge = (x: number, y: number) => warp.map(x === right ? x - (x1 - x0) * 1e-7 : x, y);
		const part = slices
			.map(({ transform, clipX0, clipX1 }, index) => {
				const a = index === 0 ? x0 : clipX0;
				const b = index === slices.length - 1 ? x1 : clipX1;
				const top = box.y0 - margin / 2;
				const bottom = box.y1 + margin / 2;
				// SVG readers anti-alias both sides of a clip. Overlap by half a
				// slide pixel along each interior seam to avoid a pale hairline.
				const side = (x: number, other: number, y: number) => {
					const p = edge(x, y);
					const q = edge(other, y);
					const dx = p.x - q.x,
						dy = p.y - q.y;
					const scale = x === x0 || x === x1 ? 0 : 0.5 / Math.max(1, Math.hypot(dx, dy));
					return (p.x + dx * scale).toFixed(3) + ',' + (p.y + dy * scale).toFixed(3);
				};
				const points = [
					side(a, b, top),
					side(b, a, top),
					side(b, a, bottom),
					side(a, b, bottom),
				].join(' ');
				const clip = define(
					(id) =>
						`<clipPath${attrs({ id })}><polygon shape-rendering="crispEdges" points="${points}"/></clipPath>`,
				);
				return `<g clip-path="url(#${clip})"><g${attrs({ transform })}>${use()}</g></g>`;
			})
			.join('');
		const region = regions[i];
		pieces.push(region ? `<g${attrs({ 'clip-path': `url(#${region})` })}>${part}</g>` : part);
	}
	return pieces.join('');
}

/** Map the whole text block between the preset's two curves. Without font outlines
 * each grapheme uses the editor's fitted transform, subdivided on tight curves. */
export function renderSvgEnvelope(options: Options): string | undefined {
	const { style, width, height, define } = options;
	const preset = style.textWarpPreset;
	if (
		!preset ||
		!hasGlyphEnvelope(preset) ||
		!(width > 0 && height > 0 && Number.isFinite(width) && Number.isFinite(height))
	)
		return;
	const rows = layout(options);
	const block = { left: 0, top: Infinity, right: 0, bottom: -Infinity };
	for (const { row, baseline } of rows) {
		block.right = Math.max(block.right, row.width);
		if (!row.glyphs.some((g) => g.run.text.trim())) continue;
		block.top = Math.min(block.top, baseline - row.fontSize * FALLBACK_CAP_HEIGHT_EM);
		block.bottom = Math.max(block.bottom, baseline + row.descent);
	}
	const warp = createEnvelopeWarp(
		preset,
		width,
		height,
		style.textWarpAdj,
		style.textWarpAdj2,
		block,
	);
	if (!warp) return;
	const regions =
		warp.clip?.regions.map(
			(region) =>
				region &&
				define(
					(id) =>
						`<clipPath${attrs({ id })}><polygon points="${region.map((p) => p.x + ',' + p.y).join(' ')}"/></clipPath>`,
				),
		) ?? [];
	const markup: string[] = [];
	for (const position of rows) {
		const { row, baseline } = position;
		let x = position.x;
		for (const { run, advance } of row.glyphs) {
			if (run.text.trim() && advance > 0) {
				const size = run.style.fontSize ?? options.fontSize;
				const box = {
					x0: x,
					x1: x + advance,
					y0: baseline - size * FALLBACK_CAP_HEIGHT_EM,
					y1: baseline,
				};
				markup.push(
					renderGlyph(warp, box, options.text(run, x, baseline, advance), options, regions),
				);
			}
			x += advance;
		}
	}
	return markup.join('') || undefined;
}
