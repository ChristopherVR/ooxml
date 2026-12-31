import { expect, it } from 'vitest';
import { roundCoordinates } from './round-coordinates';

const round = (content: string, defs = '') => {
	const svg = new DOMParser().parseFromString(
		`<svg xmlns="http://www.w3.org/2000/svg"><defs>${defs}</defs><g>${content}</g></svg>`,
		'image/svg+xml',
	).documentElement as unknown as SVGSVGElement;
	roundCoordinates(svg, svg.querySelector('svg > g')!);
	return svg;
};
const outline = (d: string, attributes = '', around = '') =>
	round(`<g ${around}><path d="${d}" ${attributes}/></g>`).querySelector('path')!.getAttribute('d');

it.each([
	['an inch wide', 'M 0.123456789 0 L 2.123456789 1.987654321', 'M 0.12346 0 L 2.12346 1.98765'],
	['under an inch', 'M 0 0 L 2.123456789 0.187654321', 'M 0 0 L 2.123457 0.187654'],
	['thin', 'M 0 0 L 2.123456789 0.012345678', 'M 0 0 L 2.1234568 0.0123457'],
	['a level line', 'M 0 0.123456789 L 2.123456789 0.123456789', 'M 0 0.12346 L 2.12346 0.12346'],
	['a curve', 'M 0 0 C 1.123456789 0 2.123456789 1 3 3 Z', 'M 0 0 C 1.12346 0 2.12346 1 3 3 Z'],
	['next to nothing', 'M 0 0 L 1e-12 0', 'M 0 0 L 1e-12 0'],
])('keeps more decimals the smaller an outline is: %s', (_, d, short) => {
	expect(outline(d)).toBe(short);
});

it('keeps all digits where a small step grows', () => {
	const arc = 'M 0.654479167 0.327239583 A 0.327239583 0.327239583 0 0 1 0 0.327239583';
	expect(outline(arc)).toBe(arc);
	const line = 'M 0 0 L 2.123456789 1.987654321';
	expect(outline(line, 'marker-end="url(#a)"')).toBe(line);
	const turned = round(
		'<g transform="matrix(0.8660254037844387 0.49999999999999994 -0.49999999999999994 0.8660254037844387 2.7559056282043457 1.1234567891234)"/>',
	);
	expect(turned.querySelector('g g')!.getAttribute('transform')).toBe(
		'matrix(0.8660254037844387 0.49999999999999994 -0.49999999999999994 0.8660254037844387 2.7559056 1.1234568)',
	);
	const dashes = round('<path stroke-dasharray="0.123456789 0.1" d="M 0 0"/>').querySelector(
		'path',
	)!;
	expect(dashes.getAttribute('stroke-dasharray')).toBe('0.123456789 0.1');
});

it('counts what an enlarged group makes of it', () => {
	const d = 'M 0 0 L 2.123456789 1.987654321';
	expect(outline(d, '', 'transform="scale(100 -100)"')).toBe('M 0 0 L 2.1234568 1.9876543');
	expect(outline(d, '', 'transform="scale(0.01)"')).toBe('M 0 0 L 2.1234568 1.9876543');
	expect(outline(d, '', 'transform="skewX(80)"')).toBe(d);
});

it('rounds places and leaves what follows a scale in one transform', () => {
	const svg = round(
		'<g transform="translate(43.70078740157486 -26.837170593217767)"/><g transform="translate(0 0.1968507839451146) scale(1 -1)"/>' +
			'<g transform="scale(50) translate(0.1968507839451146 0)"/><text x="0.19685038685439576 0.3" y="-0.0000000001" font-size="0.09448818897637795"/>',
	);
	expect([...svg.querySelectorAll('g g')].map((node) => node.getAttribute('transform'))).toEqual([
		'translate(43.7007874 -26.8371706)',
		'translate(0 0.1968508) scale(1 -1)',
		'scale(50) translate(0.1968507839451146 0)',
	]);
	const text = svg.querySelector('text')!;
	expect([text.getAttribute('x'), text.getAttribute('y')]).toEqual(['0.1968504 0.3', '0']);
	expect(text.getAttribute('font-size')).toBe('0.0944882');
});

it('rounds a clip as the shape it is used on, and no pattern', () => {
	const path = '<path d="M 0 0 L 2.123456789 1.987654321"/>';
	const svg = round(
		'<g transform="scale(10)"><path clip-path="url(#a)" d="M 0 0"/></g>',
		`<clipPath id="a">${path}</clipPath><clipPath id="b">${path}</clipPath><pattern id="p">${path}</pattern>`,
	);
	const d = (id: string) => svg.querySelector(`#${id} path`)!.getAttribute('d');
	expect([d('a'), d('b'), d('p')]).toEqual([
		'M 0 0 L 2.123457 1.987654',
		'M 0 0 L 2.123456789 1.987654321',
		'M 0 0 L 2.123456789 1.987654321',
	]);
});
