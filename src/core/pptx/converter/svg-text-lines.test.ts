import { describe, expect, it, vi } from 'vitest';
import { SvgExporter } from './SvgExporter';
import { fitSvgText, svgTextBaselines, svgTextLines } from './svg-text-lines';

it('only shrinks normal autofit text enough to fit the body when the scale was not saved', () => {
	const style = { fontSize: 20 };
	const layout = (scale: number) =>
		[[{ text: 'First', style }], [{ text: 'Second', style }]].map((line) =>
			line.map((run) => ({ ...run, style: { fontSize: run.style.fontSize * scale } })),
		);
	const geometry = { boxHeight: 30, bodyStyle: undefined, defaultFontSize: 20, spacingScale: 1 };
	expect(fitSvgText(geometry, layout)).toBeCloseTo(0.625, 2);
	expect(fitSvgText({ ...geometry, boxHeight: 48 }, layout)).toBe(1);
});

describe('static SVG text wrapping', () => {
	it('uses host font metrics and falls back when they are unavailable', () => {
		const measure = vi.fn((text: string) => text.length * 20);
		const segments = [{ text: 'one two', style: { bold: true, fontFamily: 'Verdana' } }];
		expect(
			svgTextLines(segments, 100, 24, 'Arial', measure)
				.flat()
				.map((run) => run.text),
		).toEqual(['one', 'two']);
		expect(measure).toHaveBeenCalledWith('one', {
			family: 'Verdana',
			size: 24,
			bold: true,
			italic: false,
		});
		expect(svgTextLines(segments, 100, 24, 'Arial', () => Number.NaN)).toEqual(
			svgTextLines(segments, 100, 24, 'Arial'),
		);
	});
	it('wraps rich text while preserving formatting across line breaks', () => {
		const runs = svgTextLines(
			[{ text: 'Alpha beta gamma delta', style: { bold: true } }],
			100,
			24,
			'Arial',
		);
		expect(runs.length).toBeGreaterThan(1);
		expect(
			runs
				.flat()
				.map((run) => run.text)
				.join(' '),
		).toBe('Alpha beta gamma delta');
		expect(runs.flat().every((run) => run.style.bold)).toBe(true);
	});
	it('keeps a word split across formatting runs together and honors explicit breaks', () => {
		const runs = svgTextLines(
			[
				{ text: 'Hel', style: { bold: true } },
				{ text: 'lo\nWorld', style: {} },
				{ text: '', style: {}, isParagraphBreak: true },
				{ text: 'Again', style: {} },
			],
			50,
			24,
			'Arial',
		);
		expect(runs.map((line) => line.map((run) => run.text))).toEqual([
			['Hel', 'lo'],
			['World'],
			['Again'],
		]);
	});
	it('exports wrapped and explicitly unwrapped text without losing XML escaping', () => {
		const element = {
			type: 'text' as const,
			id: 'text',
			x: 0,
			y: 0,
			width: 110,
			height: 200,
			text: 'Alpha beta gamma & delta',
			textStyle: { fontSize: 24 },
		};
		const slide = { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] };
		const wrapped = SvgExporter.exportSlide(slide, 960, 540);
		expect(wrapped.match(/<tspan/g)!.length).toBeGreaterThan(1);
		expect(wrapped).toContain('&amp;');
		element.textStyle = { fontSize: 24, textWrap: 'none' } as typeof element.textStyle;
		expect(SvgExporter.exportSlide(slide, 960, 540).match(/<tspan/g)).toHaveLength(1);
	});
});

describe('physical SVG text baselines', () => {
	it('centres the block inside unequal insets and counts empty lines', () => {
		const lines = svgTextLines([{ text: 'First\n\nLast', style: {} }], 200, 20, 'Arial');
		expect(
			svgTextBaselines(lines, {
				boxHeight: 200,
				defaultFontSize: 20,
				spacingScale: 1,
				bodyStyle: { vAlign: 'middle', bodyInsetTop: 10, bodyInsetBottom: 30, lineSpacing: 1.5 },
			}),
		).toEqual([63, 99, 135]);
	});

	it('uses a paragraph’s exact pitch and lets a later paragraph set its own ratio', () => {
		const lines = [
			[{ text: 'Exact', style: { lineSpacingExactPt: 14.5 } }],
			[{ text: 'Proportional', style: { lineSpacing: 1.5 } }],
		];
		expect(
			svgTextBaselines(lines, {
				boxHeight: 200,
				defaultFontSize: 20,
				spacingScale: 1,
				bodyStyle: { lineSpacingExactPt: 18 },
			}),
		).toEqual([15, 47]);
	});
});
