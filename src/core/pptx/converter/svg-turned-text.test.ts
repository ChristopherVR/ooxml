import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import type { PptxElement } from '../core/types/elements';
import type { PptxSlide } from '../core/types/presentation';
import { exportPptxPdf } from '../pdf-export';
import { SvgExporter } from './SvgExporter';
import { svgObjects } from './svg-objects';

const PAGE = { width: 300, height: 300 };

function slideWith(shape: object, textStyle: object): PptxSlide {
	const element = {
		id: 'shape',
		type: 'text',
		x: 50,
		y: 50,
		width: 200,
		height: 100,
		text: 'Turned',
		textStyle: { fontSize: 24, ...textStyle },
		...shape,
	} as PptxElement;
	return { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] };
}

const svgOf = (shape: object, textStyle: object) =>
	SvgExporter.exportSlide(slideWith(shape, textStyle), PAGE.width, PAGE.height, {
		physicalTextSize: true,
	});

async function spanOf(shape: object, textStyle: object) {
	const { bytes } = await exportPptxPdf({ ...PAGE, slides: [slideWith(shape, textStyle)] });
	const { spans } = await (await openPdf(bytes)).page(0);
	return spans[0]!;
}

it('turns the text body about the centre of its shape', () => {
	expect(svgOf({}, { textBodyRotation: 90 })).toContain(
		'<g transform="rotate(90,100,50)"><text x="4"',
	);
	expect(svgOf({}, {})).not.toContain('rotate(');
	expect(svgOf({}, { textBodyRotation: Number.NaN })).not.toContain('rotate(');
});

it('keeps upright text level in a turned shape', async () => {
	const svg = svgOf({ rotation: 30 }, { upright: true });
	expect(svg).toContain('translate(50,50) rotate(30,100,50)');
	expect(svg).toContain('<g transform="rotate(-30,100,50)">');
	expect((await spanOf({ rotation: 30 }, { upright: true })).angle).toBeCloseTo(0);
});

it('turns mirrored text about the centre of its text rectangle, as the slides do', () => {
	const svg = svgOf(
		{ type: 'shape', shapeType: 'rtTriangle', flipHorizontal: true },
		{ textBodyRotation: 90 },
	);
	// The rectangle of a right triangle runs from 1/12 to 7/12 of its width.
	const pivot = Number(/<g transform="rotate\(90,([\d.]+),50\)"><g/u.exec(svg)?.[1]);
	expect(pivot).toBeCloseTo(200 / 3, 3);
});

it('turns the words of a PDF, which stay text', async () => {
	const span = await spanOf({}, { textBodyRotation: 90 });
	expect(span.text).toBe('Turned');
	expect(span.angle).toBeCloseTo(-Math.PI / 2);
	// The line starts at the top of the page's middle and runs down it (points).
	expect(span.y).toBeCloseTo(3, 1);
	expect(span.x).toBeGreaterThan(112);
});

it('leaves room in an effect for text that reaches out of its box', () => {
	const glow = { glowColor: '#ff0000', glowRadius: 4 };
	const top = (textStyle: object) => {
		const svg = SvgExporter.exportSlide(
			slideWith({ shapeStyle: glow }, textStyle),
			PAGE.width,
			PAGE.height,
			{ physicalTextSize: true, objects: svgObjects({}) },
		);
		return Number(/<filter[^>]* y="(-[\d.]+)"/u.exec(svg)?.[1]);
	};
	// Turned by a quarter, the 200 px line needs 50 px above and below the 100 px box.
	expect(top({ textBodyRotation: 90 })).toBeLessThan(top({}) - 50);
});
