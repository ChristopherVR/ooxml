import { expect, it } from 'vitest';
import type { ShapePptxElement } from '../core/types/elements';
import { SvgExporter } from './SvgExporter';
import { svgTextArea } from './svg-text-area';

/** Where the first line of the shape starts on the slide, and which way it reads. */
function textStart(shape: Partial<ShapePptxElement>) {
	const element = {
		id: 'shape',
		type: 'shape',
		x: 100,
		y: 0,
		width: 300,
		height: 120,
		text: 'Label',
		textStyle: { align: 'left', bodyInsetLeft: 30, bodyInsetRight: 10 },
		...shape,
	} as ShapePptxElement;
	const svg = SvgExporter.exportSlide(
		{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] },
		960,
		540,
		{ physicalTextSize: true },
	);
	// Every transform on the way to the text, applied from the inside out.
	const transforms = [
		...svg.slice(0, svg.indexOf('<text')).matchAll(/transform="([^"]+)"/gu),
	].flatMap(([, value = '']) =>
		[...value.matchAll(/(translate|scale)\((-?[\d.]+)[ ,]+(-?[\d.]+)\)/gu)].map(
			([, name, x]) => [name, Number(x)] as const,
		),
	);
	let x = Number(/<text x="([^"]+)"/u.exec(svg)?.[1]);
	let sign = 1;
	for (const [name, value] of [...transforms].reverse()) {
		if (name === 'translate') x += value;
		else {
			x *= value;
			sign *= value;
		}
	}
	return { x, sign, area: svgTextArea(element)! };
}

it('keeps the text of a mirrored arrow in its body, away from the tip', () => {
	const plain = textStart({ shapeType: 'rightArrow' });
	const flipped = textStart({ shapeType: 'rightArrow', flipHorizontal: true });
	expect(plain.area.right).toBeGreaterThan(plain.area.left);
	expect(plain.x).toBeCloseTo(100 + plain.area.left + 30, 3);
	// The rectangle moved with the geometry; the left inset stayed on the left.
	expect(flipped).toMatchObject({ sign: 1 });
	expect(flipped.x).toBeCloseTo(100 + plain.area.right + 30, 3);
});

it('turns the text of a flipped right triangle inside its own rectangle', () => {
	const { x, sign, area } = textStart({ shapeType: 'rtTriangle', flipVertical: true });
	expect(area.right).toBeGreaterThan(area.left);
	expect(sign).toBe(-1);
	// Half a turn puts the start of the line at the right of the rectangle, less the inset.
	expect(x).toBeCloseTo(100 + 300 - area.right - 30, 3);
});
