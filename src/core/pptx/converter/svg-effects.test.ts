// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { PptxData, PptxSlide } from '../core/types/presentation';
import { exportDeckSvg, type DeckSvgOptions } from './deck-svg';
import { drawCompoundLine } from './svg-compound-line';
import { drawReflection } from './svg-reflection';

const box = { id: 'box', x: 10, y: 10, width: 200, height: 100 };
const PICTURE = 'data:image/png;base64,AAAA';

async function draw(elements: object[], options?: DeckSvgOptions) {
	const slide = { id: 's', rId: 'rId1', slideNumber: 1, elements } as PptxSlide;
	const { svgs, warnings } = await exportDeckSvg(
		{ slides: [slide], width: 320, height: 200 } as PptxData,
		options,
	);
	const root = new DOMParser().parseFromString(svgs[0] ?? '', 'image/svg+xml').documentElement;
	const all = (selector: string) => [...root.querySelectorAll(selector)];
	/** Every `url(#id)` names a definition of the file. */
	const dangling = [...(svgs[0] ?? '').matchAll(/url\(#([^)]+)\)/gu)]
		.map(([, id]) => id)
		.filter((id) => !all('[id]').some((node) => node.id === id));
	return { svg: svgs[0] ?? '', all, dangling, messages: warnings.map(({ message }) => message) };
}
const shape = (shapeStyle: object, more: object = {}) => ({
	...box,
	type: 'shape',
	shapeType: 'rect',
	shapeStyle: { fillColor: '#FF0000', fillMode: 'solid', ...shapeStyle },
	...more,
});
const text = (style: object, value = 'Hello', more: object = {}) => ({
	...box,
	type: 'text',
	text: value,
	textStyle: {},
	textSegments: [{ text: value, style }],
	...more,
});

describe('shape effects', () => {
	it.each([
		['a glow', { glowColor: '#00FF00', glowRadius: 8 }, 'feMerge'],
		['a soft edge', { softEdgeRadius: 5 }, 'feMorphology'],
		['a blur', { blurRadius: 5 }, 'feGaussianBlur'],
		['an inner shadow', { innerShadowColor: '#000000', innerShadowBlur: 4 }, 'feComposite'],
		['an outer shadow', { shadowColor: '#000000', shadowBlur: 4 }, 'feOffset'],
	])('draws %s as a filter', async (_, style, primitive) => {
		const { all, dangling, messages } = await draw([shape(style)]);
		expect(all(`filter ${primitive}`).length).toBeGreaterThan(0);
		expect(all('g[filter] rect[fill="#FF0000"]')).toHaveLength(1);
		expect({ dangling, messages }).toEqual({ dangling: [], messages: [] });
	});

	const reflected = {
		reflectionStartOpacity: 0.5,
		reflectionEndPosition: 0.4,
		reflectionScaleY: -100_000,
	};

	it('mirrors a reflection about the lower edge and lets it fade', async () => {
		const { svg, all, dangling, messages } = await draw([
			shape({
				...reflected,
				reflectionDistance: 6,
				reflectionDirection: 90,
				reflectionAlignment: 'bl',
			}),
		]);
		// The copy is a reference, so the object is written once.
		expect(all('rect[fill="#FF0000"]')).toHaveLength(1);
		expect(all('[data-reflection] > g')[0]?.getAttribute('transform')).toBe(
			'translate(0 206) scale(1 -1)',
		);
		expect(svg).toMatch(/<use href="#fx_\w+"\/>/u);
		expect(all('mask')).toHaveLength(1);
		expect(
			all('linearGradient stop').map((stop) => [
				stop.getAttribute('offset'),
				stop.getAttribute('stop-opacity'),
			]),
		).toEqual([
			['0', '0.5'],
			['0.4', '0'],
			['1', '0'],
		]);
		expect({ dangling, messages }).toEqual({ dangling: [], messages: [] });
	});

	it('does not mirror a reflection without a scale of its own, as PowerPoint does', async () => {
		const { all } = await draw([shape({ reflectionStartOpacity: 0.5, reflectionDistance: 120 })]);
		// `dir` is 0 when it is left out: to the right.
		expect(all('[data-reflection] > g')[0]?.getAttribute('transform')).toBe('translate(120 0)');
	});

	it('draws a reflection that names no more than its scale', async () => {
		const { all } = await draw([shape({ reflectionScaleY: -100_000 })]);
		expect(all('[data-reflection] > g')[0]?.getAttribute('transform')).toBe(
			'translate(0 200) scale(1 -1)',
		);
	});

	it('keeps a reflection upright below its turned shape', async () => {
		const { all, messages } = await draw([
			shape({ ...reflected, reflectionRotateWithShape: false }, { rotation: 90 }),
		]);
		// On the slide's axes the shape is 100 wide and 200 high about (100 50): its foot is at 150.
		const [faded] = all('[data-reflection]');
		expect(faded?.parentElement?.getAttribute('transform')).toMatch(/^matrix\(0 -1 1 0 /u);
		expect(Number(all('mask rect')[0]?.getAttribute('y'))).toBeGreaterThan(140);
		expect(messages).toEqual([]);
	});

	it('casts a scaled and skewed shadow of a reference to the shape', async () => {
		const { all, dangling, messages } = await draw([
			shape({
				shadowColor: '#000000',
				shadowScaleY: 50_000,
				shadowSkewX: 45 * 60_000,
				shadowAlignment: 'bl',
			}),
		]);
		expect(all('rect[fill="#FF0000"]')).toHaveLength(1);
		// x' = x + (y - 100), y' = 100 + (y - 100) / 2.
		expect(all('use')[0]?.parentElement?.getAttribute('transform')).toMatch(
			/^matrix\(1 0 1 0\.5 /u,
		);
		expect({ dangling, messages }).toEqual({ dangling: [], messages: [] });
	});

	it('gives the shadow of a line a region of its own size', async () => {
		const line = { strokeColor: '#FF0000', strokeWidth: 2, shadowColor: '#000000' };
		const { all, messages } = await draw([
			{ ...box, type: 'connector', height: 0, shapeStyle: line },
			shape({ ...line, fillMode: 'none' }, { height: 0 }),
		]);
		const filters = all('filter');
		expect(filters).toHaveLength(2);
		for (const filter of filters) {
			expect(filter.getAttribute('filterUnits')).toBe('userSpaceOnUse');
			expect(Number(filter.getAttribute('height'))).toBeGreaterThan(10);
		}
		expect(messages).toEqual([]);
	});

	it('gives the effects of a shape without paint to its text', async () => {
		const { all } = await draw([
			text({}, 'Hello', { shapeStyle: { fillMode: 'none', glowColor: '#00FF00', glowRadius: 4 } }),
		]);
		expect(all('g[filter] text')).toHaveLength(1);
	});

	it('reports effects in a place where a table has none', async () => {
		const table = {
			...box,
			type: 'table',
			shapeStyle: { softEdgeRadius: 4 },
			tableData: { columnWidths: [1], rows: [{ height: 20, cells: [{ text: 'A' }] }] },
		};
		expect((await draw([table])).messages).toEqual(['Soft edges are not drawn.']);
	});
});

describe('compound lines', () => {
	const strands = (compound: string, path: 'closed' | 'open' | 'straight') => {
		const defs: string[] = [];
		const drawn = drawCompoundLine({
			compound,
			width: 10,
			box: { width: 100, height: 0 },
			path,
			draw: (paint) => `<path stroke="${paint.stroke}" w="${paint['stroke-width']}"/>`,
			stroke: { stroke: '#F00', 'stroke-width': 10 },
			define: (markup) => {
				defs.push(markup(`d${defs.length}`));
				return `d${defs.length - 1}`;
			},
		});
		return { drawn, defs: defs.join('') };
	};

	it('cuts the gaps of double and triple lines out of the whole line', () => {
		expect(strands('dbl', 'open').defs).toContain('stroke="#000" w="3.333');
		expect(strands('tri', 'open').defs).toMatch(/stroke="#000" w="6\.66.*stroke="#fff" w="3\.33/u);
	});

	it('puts the thin strand below a line drawn to the right, and inside a closed outline', () => {
		expect(strands('thickThin', 'straight').defs).toContain('translate(0 2)');
		expect(strands('thinThick', 'straight').defs).toContain('translate(0 -2)');
		expect(strands('thickThin', 'closed').defs).toContain('<clipPath');
		expect(strands('thickThin', 'open').drawn).toBeUndefined();
	});

	it('keeps the fill of the shape out of the mask', async () => {
		const { all, dangling, messages } = await draw([
			shape({ strokeColor: '#0000FF', strokeWidth: 6, compoundLine: 'dbl' }),
		]);
		expect(all('g[mask] rect[fill="#FF0000"]')).toHaveLength(0);
		expect(all('g[mask] rect[stroke="#0000FF"]')).toHaveLength(1);
		expect({ dangling, messages }).toEqual({ dangling: [], messages: [] });
	});
});

describe('text effects', () => {
	it.each([
		['a shadow', { textShadowColor: '#000000', textShadowOffsetX: 2 }],
		['a glow', { textGlowColor: '#00FF00', textGlowRadius: 4 }],
		['a preset shadow', { textPresetShadowName: 'shdw1', textPresetShadowColor: '#000000' }],
		['an inner shadow', { textInnerShadowColor: '#000000' }],
		['a soft edge', { textSoftEdgeRadius: 2 }],
	])('draws %s around the line', async (_, style) => {
		const { all, dangling, messages } = await draw([text(style)]);
		expect(all('g[filter] text')).toHaveLength(1);
		expect({ dangling, messages }).toEqual({ dangling: [], messages: [] });
	});

	it('keeps every glyph in place when only one run has an effect', async () => {
		const { all } = await draw([
			text({}, 'One two', {
				textSegments: [
					{ text: 'One ', style: {} },
					{ text: 'two', style: { textGlowColor: '#00FF00', textGlowRadius: 4 } },
				],
			}),
		]);
		const lines = all('text');
		expect(lines.map((line) => line.textContent)).toEqual(['One two', 'One two']);
		expect(
			lines.map((line) =>
				[...line.children].map((span) => span.getAttribute('visibility') ?? 'shown'),
			),
		).toEqual([
			['shown', 'hidden'],
			['hidden', 'shown'],
		]);
		expect(lines.map((line) => line.closest('[filter]') !== null)).toEqual([false, true]);
	});

	it('draws a reflection below the line', async () => {
		const { all } = await draw([text({ textReflection: true, textReflectionScaleY: -100_000 })]);
		// The copy is a reference and hidden from screen readers: the words are in the file once.
		expect(all('g[mask][aria-hidden="true"] use')).toHaveLength(1);
		expect(all('text')).toHaveLength(1);
	});

	it('fills text with a pattern', async () => {
		const { all, dangling, messages } = await draw([
			text({ textFillPattern: 'pct50', textFillPatternForeground: '#FF0000' }),
		]);
		expect(all('tspan')[0]?.getAttribute('fill')).toMatch(/^url\(#patt_/u);
		expect({ dangling, messages }).toEqual({ dangling: [], messages: [] });
	});

	it('draws the effects of a table cell and of a field', async () => {
		const glow = { textGlowColor: '#00FF00', textGlowRadius: 4 };
		const { all, messages } = await draw([
			{
				...box,
				type: 'table',
				tableData: {
					columnWidths: [1],
					rows: [
						{ height: 40, cells: [{ text: 'A', textSegments: [{ text: 'A', style: glow }] }] },
					],
				},
			},
			text({}, '', { textSegments: [{ text: '', fieldType: 'slidenum', style: glow }] }),
		]);
		expect(all('g[filter] text')).toHaveLength(2);
		expect(messages).toEqual([]);
	});
});

describe('text columns', () => {
	const body = (textStyle: object, lines: number) =>
		text({}, '', {
			height: 60,
			text: 'x',
			textStyle: {
				columnCount: 2,
				columnSpacing: 20,
				bodyInsetTop: 0,
				bodyInsetBottom: 0,
				...textStyle,
			},
			textSegments: Array.from({ length: lines }, (_, index) => [
				...(index ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
				{ text: `L${index}`, style: { fontSize: 20 } },
			]).flat(),
		});
	const places = async (element: object) => {
		const { all, messages } = await draw([element]);
		expect(messages).toEqual([]);
		return all('text')
			.filter((line) => line.textContent)
			.map((line) => [Number(line.getAttribute('x')), Number(line.getAttribute('y'))] as const);
	};

	it('fills the first column before the second', async () => {
		const [first, second, third] = await places(body({}, 3));
		expect(second?.[0]).toBe(first?.[0]);
		expect(third?.[0]).toBeGreaterThan(100);
		expect(third?.[1]).toBeCloseTo(first?.[1] ?? 0, 3);
	});

	it('starts at the right with columns from right to left', async () => {
		const [first, , third] = await places(body({ rtlColumns: true }, 3));
		expect(first?.[0]).toBeGreaterThan(third?.[0] ?? Infinity);
	});

	it('keeps what is too much for every column in the last one', async () => {
		const lines = await places(body({}, 6));
		expect(new Set(lines.map(([x]) => x)).size).toBe(2);
		expect(lines.at(-1)?.[1]).toBeGreaterThan(60);
	});
});

describe('picture bullets', () => {
	const bulleted = (imageDataUrl: string | undefined, lines = 1) =>
		text({}, 'Point', {
			paragraphIndents: Array.from({ length: lines }, () => ({ marginLeft: 20, indent: -20 })),
			textSegments: Array.from({ length: lines }, (_, index) => [
				...(index ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
				{ text: '', style: {}, bulletInfo: { imageRelId: 'rId2', imageDataUrl } },
				{ text: 'Point', style: { fontSize: 20 } },
			]).flat(),
		});

	it('draws each bullet from one copy of the picture', async () => {
		const { svg, all, dangling, messages } = await draw([bulleted(PICTURE, 3)]);
		expect(svg.split(PICTURE)).toHaveLength(2);
		expect(all('rect[fill^="url(#fx_"]')).toHaveLength(3);
		expect({ dangling, messages }).toEqual({ dangling: [], messages: [] });
	});

	it('draws a dot for a picture outside the file and never names its address', async () => {
		const { svg, messages } = await draw([bulleted('https://pptx.test/bullet.png')]);
		expect(svg).toContain('•');
		expect(svg).not.toContain('pptx.test');
		expect(messages).toContain('A picture bullet was drawn as a dot.');
	});
});

it('tells content that is missing from content that looks different', async () => {
	const kinds = async (element: object) => {
		const slide = { id: 's', rId: 'rId1', slideNumber: 1, elements: [element] } as PptxSlide;
		const { warnings } = await exportDeckSvg({
			slides: [slide],
			width: 320,
			height: 200,
		} as PptxData);
		return warnings.map(({ kind }) => kind);
	};
	const text = (textStyle: object, segment: object = {}) => ({
		...box,
		type: 'text',
		text: '\u6587\u5b57',
		textStyle,
		textSegments: [{ text: '\u6587\u5b57', style: {}, ...segment }],
	});
	await expect(kinds(text({ textDirection: 'eaVert' }))).resolves.toEqual([]);
	await expect(
		kinds(text({ textDirection: 'eaVert', textWarpPreset: 'textWave1' })),
	).resolves.toEqual(['approximated']);
	await expect(kinds(text({}, { rubyText: 'a' }))).resolves.toEqual(['missing']);
	await expect(
		kinds({ ...box, type: 'picture', imageData: 'https://pptx.test/a.png' }),
	).resolves.toContain('missing');
	await expect(kinds({ ...box, type: 'unknown' })).resolves.toEqual(['missing']);
	await expect(kinds(shape({ shape3d: { bevelTopType: 'circle' } }))).resolves.toEqual([
		'approximated',
	]);
});

it('draws a reflection with values that are no numbers from its defaults', () => {
	const define = (markup: (id: string) => string) => (markup('id'), 'id');
	const area = { x: 0, y: 0, width: 10, height: 10 };
	for (const broken of [
		{ reflectionScaleY: Number.NaN, reflectionSkewX: Number.POSITIVE_INFINITY },
		{ reflectionDistance: Number.NaN, reflectionDirection: Number.NaN },
		{ reflectionBlurRadius: Number.POSITIVE_INFINITY },
	])
		expect(drawReflection('<g/>', area, broken, 0, define)).not.toMatch(/NaN|Infinity/u);
	expect(drawReflection('<g/>', area, { reflectionSkewX: 5_400_000 }, 0, define)).toContain(
		'matrix(',
	);
});

it('stops at the time limit, says so and never writes an address it did not read', async () => {
	const slide = {
		id: 's',
		rId: 'rId1',
		slideNumber: 1,
		elements: [shape({})],
		backgroundImage: 'https://pptx.test/background.png',
	} as unknown as PptxSlide;
	const { svgs, warnings } = await exportDeckSvg(
		{ slides: [slide, slide], width: 320, height: 200 } as PptxData,
		{ timeLimitMs: 0 },
	);
	expect(svgs).toHaveLength(2);
	expect(svgs.join('')).not.toMatch(/pptx\.test|#FF0000/u);
	expect(warnings).toEqual([
		{
			message: 'Objects were left out: the export reached its time limit.',
			kind: 'missing',
			slides: [1, 2],
		},
	]);
});
