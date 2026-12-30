import { describe, expect, it } from 'vitest';
import { GLYPH_ENVELOPE_PRESETS } from '../../drawingml/text-warp';
import type { PptxSlide } from '../core/types/presentation';
import type { TextPptxElement } from '../core/types/elements';
import type { TextStyle } from '../core/types/text';
import { SvgExporter } from './SvgExporter';

function wordArt(style: TextStyle, text = 'Hello'): TextPptxElement {
	return {
		type: 'text',
		id: 'wordart',
		x: 20,
		y: 40,
		width: 200,
		height: 100,
		text,
		textStyle: { fontSize: 20, ...style },
	};
}

function slide(...elements: PptxSlide['elements']): PptxSlide {
	return { id: 's', rId: 'rId1', slideNumber: 1, elements };
}

describe('WordArt in headless SVG', () => {
	it('centres each line on its own arc and keeps runs, escaping and explicit breaks', () => {
		const el = wordArt({ textWarpPreset: 'textArchUp', bold: true });
		el.textSegments = [
			{ text: 'A & ', style: { color: '#ab1234' } },
			{ text: '<B>', style: { italic: true, bold: false } },
			{ text: '\n', style: {} },
			{ text: 'C', style: { fontSize: 15 } },
		];
		const svg = SvgExporter.exportSlide(slide(el), 640, 480);
		expect(svg).toContain('d="M -24,56.3 A 124,74 0 0,1 224,56.3"');
		expect(svg).toContain('d="M 0,56.3 A 100,50 0 0,1 200,56.3"');
		expect(svg.match(/startOffset="50%"/g)).toHaveLength(2);
		expect(svg).toContain('fill="#ab1234" font-weight="bold">A &amp; </tspan>');
		expect(svg).toContain('<tspan font-style="italic">&lt;B&gt;</tspan>');
		expect(svg).toContain('font-size="15" font-weight="bold">C</tspan>');
		expect(el.textSegments[0]?.style).toEqual({ color: '#ab1234' });
	});

	it('uses slide-local references even with repeated element ids and flipped shapes', () => {
		const down = wordArt({ textWarpPreset: 'textArchDown' });
		const loop = wordArt({ textWarpPreset: 'textCircle' });
		const button = wordArt({ textWarpPreset: 'textButton', textWarpAdj: 0 });
		const svg = SvgExporter.exportSlide(
			slide(down, { ...loop, flipHorizontal: true }, button),
			640,
			480,
		);
		const paths = [...svg.matchAll(/<path id="([^"]+)" d="([^"]+)"/g)];
		const references = [...svg.matchAll(/<textPath href="#([^"]+)"/g)].map((match) => match[1]);
		expect(new Set(references).size).toBe(3);
		expect(references).toEqual(paths.map((match) => match[1]));
		expect(paths[0]?.[2]).toBe('M 0,58.5 A 100,50 0 0,0 200,58.5');
		expect(paths[1]?.[2]?.match(/A 103,37.25/g)).toHaveLength(2);
		expect(paths[2]?.[2]).toBe('M 200,43.7 A 100,50 0 0,1 0,43.7');
	});

	it('fits long mixed-size text to the authored sweep without automatic wrapping', () => {
		const el = wordArt({ textWarpPreset: 'textArchUp', textWarpAdj: 225 * 60000 });
		el.height = 200;
		el.textSegments = [
			{ text: 'one two ', style: {} },
			{ text: 'three', style: { fontSize: 40 } },
		];
		const svg = SvgExporter.exportSlide(slide(el), 640, 480, { measureText: () => 100 });
		expect(svg.match(/<textPath /g)).toHaveLength(1);
		const sizes = [...svg.matchAll(/<tspan font-size="([^"]+)"/g)].map((match) => Number(match[1]));
		// A quarter-circle of radius 100 has room for 50 pi px, against 200 px of text.
		expect(sizes[0]).toBeCloseTo(5 * Math.PI);
		expect(sizes[1]).toBeCloseTo(10 * Math.PI);
	});

	it('maps every envelope preset to finite transforms and resolves all slice references', () => {
		for (const preset of GLYPH_ENVELOPE_PRESETS) {
			const el = wordArt({ textWarpPreset: preset as TextStyle['textWarpPreset'] }, 'WAVE');
			const svg = SvgExporter.exportSlide(slide(el), 640, 480);
			expect(svg, preset).toContain('transform="matrix(');
			expect(svg, preset).not.toMatch(/NaN|Infinity|undefined/);
			expect(svg.match(/<tspan /g), preset).toHaveLength(4);
			const ids = Array.from(svg.matchAll(/ id="([^"]+)"/g), (m) => m[1]);
			const lookup = new Set(ids);
			expect(lookup.size).toBe(ids.length);
			for (const match of svg.matchAll(/(?:href="#|url\(#)(warp_\d+_\d+)/g))
				expect(lookup.has(match[1]), preset).toBe(true);
		}
	});

	it('slices wide glyphs, keeps combining marks together and carries styling through the warp', () => {
		const el = wordArt({ textWarpPreset: 'textCanUp', textWarpAdj: 66667, bold: true });
		el.textSegments = [
			{ text: 'W\u0301', style: { color: '#882299' } },
			{ text: '&', style: { italic: true } },
		];
		const svg = SvgExporter.exportSlide(slide(el), 640, 480);
		expect(svg.match(/<use /g)!.length).toBeGreaterThan(2);
		expect(svg.match(/<tspan /g)).toHaveLength(2);
		expect(svg).toMatch(/<tspan [^>]*fill="#882299"[^>]*font-weight="bold"[^>]*>W\u0301<\/tspan>/);
		expect(svg).toMatch(/font-style="italic"[^>]*>&amp;<\/tspan>/);
		expect(el.textSegments[0]!.style).toEqual({ color: '#882299' });
	});

	it('fits short rows into one envelope and obeys text wrap and explicit line breaks', () => {
		const render = (value: string, wrap: TextStyle['textWrap']) => {
			const el = wordArt({ textWarpPreset: 'textPlain', textWrap: wrap, align: 'right' }, value);
			el.width = 65;
			const svg = SvgExporter.exportSlide(slide(el), 640, 480, {
				measureText: (text) => text.length * 10,
			});
			return Array.from(svg.matchAll(/<text x="([^"]+)" y="([^"]+)"/g), (m) => [
				Number(m[1]),
				Number(m[2]),
			]);
		};
		const wrapped = render('ABC D', 'square');
		expect(wrapped.map((p) => p[0])).toEqual([0, 10, 20, 20]);
		expect(wrapped.at(-1)![1]).toBeGreaterThan(wrapped[0]![1]!);
		expect(render('ABC\nD', 'none')).toEqual(wrapped);
		expect(render('ABC D', 'none')).toEqual([
			[0, 0],
			[10, 0],
			[20, 0],
			[40, 0],
		]);
	});

	it('clips both halves of a ring when one glyph crosses the seam', () => {
		const el = wordArt({ textWarpPreset: 'textRingOutside' }, 'M');
		const svg = SvgExporter.exportSlide(slide(el), 640, 480);
		const regions = Array.from(
			svg.matchAll(/<clipPath id="([^"]+)"><polygon points=/g),
			(match) => match[1],
		);
		expect(regions).toHaveLength(2);
		expect(svg.match(/>M<\/tspan>/g)).toHaveLength(1);
		for (const id of regions) expect(svg).toContain(`clip-path="url(#${id})"`);
	});
	it('stretches the middle of an Inflate caption more than its edges', () => {
		const el = wordArt(
			{ textWarpPreset: 'textInflate', textWarpAdj: 20000, textWrap: 'none' },
			'I'.repeat(25),
		);
		const svg = SvgExporter.exportSlide(slide(el), 640, 480, {
			measureText: (text) => text.length * 7,
		});
		const scales = Array.from(svg.matchAll(/transform="matrix\(([^)]+)\)"/g), (m) =>
			Number(m[1]!.split(' ')[3]),
		);
		expect(scales.length).toBeGreaterThanOrEqual(25);
		expect(scales[Math.floor(scales.length / 2)]!).toBeGreaterThan(scales[0]! * 1.2);
		expect(scales.at(-1)).toBeCloseTo(scales[0]!, 4);
	});
	it('retains positioned text for degenerate boxes and consumers without warp support', () => {
		const el = wordArt({ textWarpPreset: 'textArchUp' });
		for (const svg of [
			SvgExporter.exportSlide(slide(el), 640, 480, { physicalTextSize: true, textPaths: false }),
			SvgExporter.exportSlide(slide(wordArt({ textWarpPreset: 'textWave1' })), 640, 480, {
				textPaths: false,
			}),
			SvgExporter.exportSlide(slide({ ...el, width: 0 }), 640, 480),
			SvgExporter.exportSlide(slide({ ...el, width: 0 }), 640, 480, { physicalTextSize: true }),
		]) {
			expect(svg).not.toContain('<textPath');
			expect(svg).not.toContain('warp_');
			expect(svg).toContain('>Hello</tspan>');
		}
	});
});
