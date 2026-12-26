import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PptxHandler } from '../index';
import { placedSvgText } from '../test-support/svg-glyphs';
import type { PptxElement } from '../core/types/elements';
import type { PptxSlide } from '../core/types/presentation';
import { exportDeckSvg } from './export-deck-svg';
import { SvgExporter } from './SvgExporter';
import { svgVerticalText } from './svg-vertical-text';

interface Measured {
	upright: [text: string, centre: number, baseline: number][];
	turned: [text: string, x: number, y: number, angle: number][];
}

const FIXTURES = new URL('../pdf-export/__fixtures__/vertical-text/', import.meta.url);
/** The fonts give these glyphs of their own in vertical text, which are placed elsewhere. */
const VERTICAL_FORMS = /[、（）]/u;
const TOLERANCE_PT = 1.5;

const near = (actual: { x: number; y: number }, x: number, y: number, tolerance: number) =>
	Math.abs(actual.x - x) <= tolerance && Math.abs(actual.y - y) <= tolerance;

async function deck() {
	const source = await readFile(new URL('vertical-text.pptx', FIXTURES));
	const handler = new PptxHandler();
	try {
		return await exportDeckSvg(await handler.load(new Uint8Array(source).buffer));
	} finally {
		handler.dispose();
	}
}

it('sets vertical and stacked text where PowerPoint does', async () => {
	const measured: Measured[] = JSON.parse(
		await readFile(new URL('powerpoint.json', FIXTURES), 'utf8'),
	);
	const { svgs, warnings } = await deck();
	expect(warnings).toEqual([]);
	for (const [index, slide] of measured.entries()) {
		const text = await placedSvgText(svgs[index]!);
		const cells = text.filter(
			({ angle, anchor, text: shown }) =>
				angle === 0 && anchor === 'middle' && !VERTICAL_FORMS.test(shown),
		);
		const left = [...slide.upright];
		for (const cell of cells) {
			// PowerPoint rounds a shrunk font size to a whole point (13 instead of 12.5 on slide 2).
			const shrunk = index === 1 && cell.x > 640 && cell.x < 790 && cell.y > 170;
			const at = left.findIndex(
				([shown, x, y]) => shown === cell.text && near(cell, x, y, shrunk ? 5 : TOLERANCE_PT),
			);
			expect(at, `${cell.text} at ${cell.x}, ${cell.y} on slide ${index + 1}`).not.toBe(-1);
			left.splice(at, 1);
		}
		const turned = text.filter(({ angle }) => angle !== 0);
		expect(turned.length).toBeGreaterThan(0);
		for (const run of turned) {
			const [first] = Array.from(run.text.trimStart());
			if (!first || first !== run.text[0] || VERTICAL_FORMS.test(first)) continue;
			expect(
				slide.turned.some(
					([shown, x, y, angle]) =>
						shown === first && angle === run.angle && near(run, x, y, TOLERANCE_PT),
				),
				`${run.text} at ${run.x}, ${run.y} on slide ${index + 1}`,
			).toBe(true);
		}
	}
});

const slideOf = (element: object): PptxSlide => ({
	id: 'slide',
	rId: 'rId1',
	slideNumber: 1,
	elements: [
		{ id: 'text', type: 'text', x: 0, y: 0, width: 200, height: 200, ...element } as PptxElement,
	],
});

const draw = (element: object, physicalTextSize = true) =>
	SvgExporter.exportSlide(slideOf(element), 400, 400, {
		physicalTextSize,
		forBrowser: true,
		verticalText: svgVerticalText,
	});

it('underlines and strikes a column with one line beside or through it', () => {
	const style = { fontSize: 20, textDirection: 'eaVert' };
	const svg = draw({
		text: '漢字',
		textStyle: style,
		textSegments: [{ text: '漢字', style: { ...style, underline: true, strikethrough: true } }],
	});
	expect(svg).not.toContain('text-decoration');
	expect(svg.match(/<rect[^>]*width="40"/gu)).toHaveLength(2);
	expect(svg.match(/<tspan/gu)).toHaveLength(2);
});

it('leaves the order of right-to-left words in sideways text to the reader', () => {
	const style = { fontSize: 20, textDirection: 'eaVert' };
	const words = (rtl: boolean) =>
		draw({
			text: '\u05d0\u05d1 12 ab',
			textStyle: { ...style, rtl },
			textSegments: ['\u05d0\u05d1 ', '12 ', 'ab'].map((text) => ({ text, style })),
		});
	// One text element, so that the words of all runs are put in order together.
	expect(words(false).match(/<text/gu)).toHaveLength(1);
	expect(words(false)).not.toContain('direction="rtl"');
	expect(words(true).match(/<text/gu)).toHaveLength(1);
	expect(words(true)).toContain('direction="rtl"');
});

it('keeps text and colours of a hostile file escaped', () => {
	const style = { fontSize: 20, textDirection: 'wordArtVert', highlightColor: '"/><script>' };
	const svg = draw({ text: '<&"', textStyle: style, textSegments: [{ text: '<&"', style }] });
	expect(svg).not.toContain('<script');
	expect(svg).toContain('>&lt;</tspan>');
	expect(svg).toContain('>&amp;</tspan>');
});

it('leaves text alone that is not vertical, and drawings without physical text sizes', () => {
	for (const textDirection of [undefined, 'horizontal', 'vertical', 'vertical270'] as const)
		expect(svgVerticalText(textDirection, undefined)).toBeUndefined();
	const element = { text: '漢字', textStyle: { fontSize: 20, textDirection: 'eaVert' } };
	expect(draw(element, false)).not.toContain('rotate(-90)');
	expect(draw(element)).toContain('rotate(-90)');
});

it('grows a table row for horizontal text only, as PowerPoint does', () => {
	const heightWith = (textDirection?: string) => {
		const svg = draw({
			type: 'table',
			width: 80,
			height: 80,
			tableData: {
				columnWidths: [1],
				rows: [
					{
						height: 80,
						cells: [
							{
								text: 'The quick brown fox jumps over the lazy dog',
								style: { backgroundColor: '#336699', fontSize: 24, textDirection },
							},
						],
					},
				],
			},
		});
		return Number(/<rect[^>]*height="([\d.]+)"[^>]*fill="#336699"/u.exec(svg)?.[1]);
	};
	expect(heightWith()).toBeGreaterThan(200);
	for (const direction of [
		'vert',
		'vert270',
		'eaVert',
		'mongolianVert',
		'wordArtVert',
		'wordArtVertRtl',
	])
		expect(heightWith(direction), direction).toBe(80);
});
