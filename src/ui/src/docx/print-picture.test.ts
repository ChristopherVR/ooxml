// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';

import type { ThemeCatalog } from 'ooxml-core/docx';

import { pictureElement, sanitizeChartSvg } from './print-picture';

const object = (svg: string) => ({
	partName: '',
	contentType: '',
	widthPx: 100,
	heightPx: 50,
	chart: { svg, label: 'Chart' },
});

describe('pictureElement chart SVG sanitising', () => {
	it('drops scripts, foreignObject, event handlers and unsafe links', () => {
		const svg =
			'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" onload="alert(1)">' +
			'<script>alert(2)</script>' +
			'<foreignObject><div>x</div></foreignObject>' +
			'<rect width="10" height="10" onclick="alert(3)"/>' +
			'<a href="javascript:alert(4)"><text>bad</text></a>' +
			'<a xlink:href="https://example.com/x"><text>remote</text></a>' +
			'<use href="#shape1"/>' +
			'<image xlink:href="data:image/png;base64,iVBORw0KGgo="/>' +
			'</svg>';

		const element = pictureElement(object(svg), undefined);
		const root = element.querySelector('svg');

		expect(root).not.toBeNull();
		expect(root!.hasAttribute('onload')).toBe(false);
		expect(element.querySelector('script')).toBeNull();
		expect(element.querySelector('foreignObject')).toBeNull();
		expect(element.querySelector('rect')!.hasAttribute('onclick')).toBe(false);
		expect(element.querySelectorAll('a')[0]!.hasAttribute('href')).toBe(false);
		expect(element.querySelectorAll('a')[1]!.getAttribute('xlink:href')).toBeNull();
		expect(element.querySelector('use')!.getAttribute('href')).toBe('#shape1');
		expect(element.querySelector('image')!.getAttribute('xlink:href')).toMatch(/^data:image\/png/u);
		expect(element.innerHTML).not.toContain('alert(');
		expect(element.innerHTML).not.toContain('example.com');
	});

	it('sanitises an SVG element in place', () => {
		const doc = new DOMParser().parseFromString(
			'<svg xmlns="http://www.w3.org/2000/svg"><script>x</script><g onmouseover="x"/></svg>',
			'image/svg+xml',
		);
		const svg = doc.documentElement;

		sanitizeChartSvg(svg);

		expect(svg.getElementsByTagName('script')).toHaveLength(0);
		expect(svg.getElementsByTagName('g')[0]!.hasAttribute('onmouseover')).toBe(false);
	});
});

describe('pictureElement drawing shapes', () => {
	const svg = '<svg xmlns="http://www.w3.org/2000/svg"><path d="M0 0 L100 0 L50 50 Z"/></svg>';

	it('marks a shape so its outline is not clipped to the box', () => {
		const shape = pictureElement(
			{ ...object(svg), chart: { svg, label: 'Shape', shape: true } },
			undefined,
		);
		expect(shape.classList.contains('dve-print-shape')).toBe(true);
		expect(pictureElement(object(svg), undefined).classList.contains('dve-print-shape')).toBe(
			false,
		);
	});
});

it('places a scaled shadow behind a picture without changing the picture box', () => {
	const picture = pictureElement(
		{
			partName: 'word/media/image.png',
			contentType: 'image/png',
			altText: 'A chart screenshot',
			widthPx: 100,
			heightPx: 50,
			shadow: {
				color: '000000',
				opacity: 0.5,
				blur: 0,
				dx: -10,
				dy: 5,
				extent: { widthPx: 200, heightPx: 75 },
			},
		},
		() => 'blob:attachment',
	);
	const silhouette = picture.querySelector<HTMLElement>('[aria-hidden="true"]');
	expect(silhouette?.style).toMatchObject({
		left: '-10px',
		top: '5px',
		width: '200px',
		height: '75px',
	});
	expect(picture.style).toMatchObject({ width: '100px', height: '50px' });
	expect(picture.lastElementChild?.getAttribute('alt')).toBe('A chart screenshot');
});

describe('pictureElement horizontal line', () => {
	it('draws the rule 2.5 pt above the bottom of its room, in the line colour', () => {
		const element = pictureElement(
			{
				partName: '',
				contentType: '',
				widthPx: 600,
				heightPx: 20,
				rule: { heightPx: 2, color: '#a0a0a0', fraction: 1, shaded: false },
			},
			undefined,
		);
		const rule = element.querySelector('span')!;
		expect(element.style.width).toBe('600px');
		expect(rule.style.height).toBe('2px');
		expect(rule.style.bottom).toBe(`${2.52 * (4 / 3)}px`);
		expect(rule.style.backgroundColor).toBe('rgb(160, 160, 160)');
	});
});

it.each([
	[
		'the document theme',
		{ colors: { accent1: 'FF0000' } },
		'0 0 0 0 1 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0',
	],
	[
		'the default Office theme without a theme part',
		undefined,
		`0 0 0 0 ${0x44 / 255} 0 0 0 0 ${0x72 / 255} 0 0 0 0 ${0xc4 / 255} 0 0 0 1 0`,
	],
])('draws a theme colour of a Graphics Fill in the colour of %s', (_name, theme, values) => {
	const element = pictureElement(
		{
			partName: 'word/media/icon.svg',
			contentType: 'image/svg+xml',
			widthPx: 40,
			heightPx: 40,
			pictureFill: {
				kind: 'picture',
				effects: [
					{
						kind: 'standard',
						name: 'clrRepl',
						colors: [{ kind: 'scheme', value: 'accent1', transforms: [] }],
					},
				],
			},
		},
		() => 'blob:icon',
		undefined,
		undefined,
		theme as unknown as ThemeCatalog | undefined,
	);
	expect(element.querySelector('feColorMatrix')?.getAttribute('values')).toBe(values);
});
