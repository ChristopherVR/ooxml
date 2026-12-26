import { describe, expect, it } from 'vitest';

import { contrastRatio } from '../../color/contrast';
import type { PptxElement, ShapePptxElement } from '../core/types';
import { listTextSmartArtLayouts } from '../core/utils/smartart-builtin-layouts/text-layout-offer';
import {
	applyDesignIdea,
	DESIGN_DECORATION_NAME,
	MAX_DESIGN_IDEAS,
	suggestDesigns,
	type DesignIdea,
	type DesignInput,
} from './index';
import { body, footer, picture, slide, text, title } from './slides';
import { paragraphsOf } from './text';

const POINTS = ['Sales rose in the north', 'Costs fell in the south', 'New offices in the west'];

const suggest = (input: DesignInput) => suggestDesigns(input, { timeLimitMs: Infinity });
const families = (ideas: readonly DesignIdea[]) => new Set(ideas.map(({ family }) => family));

interface Box {
	x: number;
	y: number;
	width: number;
	height: number;
}
const overlaps = (a: Box, b: Box) =>
	Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x) > 1.5 &&
	Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y) > 1.5;

/** What must hold for every idea: checked from the finished elements, not from the plan. */
function expectSound(input: DesignInput, idea: DesignIdea): void {
	const added = new Set(idea.addedIds);
	const content = idea.elements.filter(({ id }) => !added.has(id));
	const before = input.slide.elements;
	expect(content.map(({ id }) => id).sort()).toEqual(before.map(({ id }) => id).sort());
	expect(new Set(idea.elements.map(({ id }) => id)).size).toBe(idea.elements.length);
	for (const element of idea.elements) {
		expect(element.x).toBeGreaterThanOrEqual(-0.5);
		expect(element.y).toBeGreaterThanOrEqual(-0.5);
		expect(element.x + element.width).toBeLessThanOrEqual(input.width + 0.5);
		expect(element.y + element.height).toBeLessThanOrEqual(input.height + 0.5);
		const original = before.find(({ id }) => id === element.id);
		if (!original) continue;
		expect(paragraphsOf(element).map((line) => line.text)).toEqual(
			paragraphsOf(original).map((line) => line.text),
		);
	}
	for (const [index, element] of content.entries()) {
		const isBackdrop = element.width >= input.width - 1 && element.height >= input.height - 1;
		for (const other of content.slice(index + 1)) {
			if (!isBackdrop)
				expect([element.id, other.id, overlaps(element, other)]).toEqual([
					element.id,
					other.id,
					false,
				]);
		}
	}
	for (const [index, element] of idea.elements.entries()) {
		if (element.type !== 'text' || element.id === idea.smartArt?.elementId) continue;
		const under = idea.elements
			.slice(0, index)
			.filter((other) => added.has(other.id) && overlaps(other, element)) as ShapePptxElement[];
		const fill = under.at(-1)?.shapeStyle?.fillColor ?? '#FFFFFF';
		for (const { style, text: words } of element.textSegments ?? []) {
			if (words.trim()) expect(contrastRatio(style.color!, fill)).toBeGreaterThanOrEqual(4.5);
		}
	}
}

describe('suggestDesigns', () => {
	it.each<[string, PptxElement[], string[]]>([
		[
			'a cover',
			[title(), text('sub', ['Annual report'], { placeholder: 'subtitle' })],
			['titlePanel', 'titleBand', 'accentLine'],
		],
		['a list', [title(), body(POINTS)], ['listSmartArt', 'titlePanel', 'titleBand', 'accentLine']],
		['a long list', [title(), body([...POINTS, ...POINTS, ...POINTS])], ['listColumns']],
		[
			'steps',
			[title(), body(['Plan', 'Build', 'Test', 'Ship'], { isNumbered: true })],
			['process'],
		],
		['dates', [title(), body(['2019: founded', '2021: first shop', '2024: abroad'])], ['timeline']],
		['one picture', [title(), picture('p1')], ['pictureFull', 'pictureHalf', 'pictureGrid']],
		[
			'a picture and text',
			[title(), body(POINTS), picture('p1')],
			['pictureFull', 'pictureHalf', 'pictureGrid'],
		],
		[
			'four pictures',
			[title(), ...['p1', 'p2', 'p3', 'p4'].map((id) => picture(id))],
			['pictureHalf', 'pictureGrid'],
		],
		[
			'three pictures',
			[title(), ...['p1', 'p2', 'p3'].map((id) => picture(id))],
			['pictureStrip', 'pictureGrid'],
		],
		['a picture alone', [picture('p1', 900, 520)], ['pictureFull', 'pictureGrid']],
		['a list with a number', [title(), body(POINTS), footer()], ['listSmartArt', 'titlePanel']],
	])('has sound ideas for %s', async (_, elements, expected) => {
		const input = slide(elements);
		const { ideas, reason, isPartial } = await suggest(input);
		expect(reason).toBeUndefined();
		expect(isPartial).toBe(false);
		expect(ideas.length).toBeGreaterThan(0);
		expect(ideas.length).toBeLessThanOrEqual(MAX_DESIGN_IDEAS);
		for (const family of expected) expect(families(ideas)).toContain(family);
		for (const idea of ideas) expectSound(input, idea);
		expect(new Set(ideas.map(({ id }) => id)).size).toBe(ideas.length);
	});

	it('shows different kinds first and gives the same order every time', async () => {
		const input = slide([title(), body(POINTS)]);
		const first = await suggest(input);
		expect((await suggest(input)).ideas.map(({ id }) => id)).toEqual(
			first.ideas.map(({ id }) => id),
		);
		const kinds = families(first.ideas);
		expect(families(first.ideas.slice(0, kinds.size))).toEqual(kinds);
	});

	it('does not change what it is given', async () => {
		const input = slide([title(), body(POINTS), picture('p1')]);
		const copy = structuredClone(input.slide);
		await suggest(input);
		expect(input.slide).toEqual(copy);
	});

	it('stays sound for slides of any mix and proportion', async () => {
		let seed = 7;
		const random = (count: number) => {
			seed = (seed * 48271) % 2147483647;
			return seed % count;
		};
		const words = [
			'growth',
			'of',
			'the',
			'International',
			'plan',
			'2024',
			'costs',
			'\u6210\u9577\u6226\u7565',
		];
		const phrase = (length: number) =>
			Array.from({ length }, () => words[random(words.length)]).join(' ');
		let count = 0;
		for (let round = 0; round < 300; round += 1) {
			const elements: PptxElement[] = [];
			if (random(5) > 0) elements.push(title(phrase(1 + random(9))));
			if (random(3) > 0) {
				const lines = Array.from({ length: 1 + random(9) }, () => phrase(1 + random(12)));
				elements.push(
					body(lines, {
						fontSize: 20 + random(16),
						isNumbered: random(2) === 0,
						levels: lines.map((_, index) => (index > 0 ? random(2) : 0)),
						color: ['#000000', '#FFFFFF', '#4472C4'][random(3)]!,
					}),
				);
			}
			const pictures = random(5);
			for (let index = 0; index < pictures; index += 1) {
				elements.push(picture(`p${index}`, 200 + random(700), 200 + random(500)));
			}
			if (random(2) === 0) elements.push(footer());
			const [width, height] = [
				[1280, 720],
				[960, 720],
				[720, 1280],
			][random(3)] as [number, number];
			const number = elements.find(({ id }) => id === 'number');
			if (number) Object.assign(number, { x: width - 300, y: height - 53 });
			const input = slide(elements, { width, height });
			const { ideas } = await suggest(input);
			count += ideas.length;
			for (const idea of ideas) expectSound(input, idea);
		}
		expect(count).toBeGreaterThan(900);
	});

	it('names only SmartArt layouts Convert to SmartArt offers', async () => {
		const offered = new Set(listTextSmartArtLayouts().map(({ id }) => id));
		for (const lines of [POINTS, ['2019: a', '2020: b', '2021: c']]) {
			for (const isNumbered of [false, true]) {
				const { ideas } = await suggest(slide([title(), body(lines, { isNumbered })]));
				for (const { smartArt } of ideas)
					if (smartArt) expect(offered).toContain(smartArt.layoutId);
			}
		}
	});

	it('keeps levels out of layouts that would flatten them', async () => {
		const { ideas } = await suggest(
			slide([title(), body(['One', 'Detail', 'Two', 'Detail'], { levels: [0, 1, 0, 1] })]),
		);
		const layouts = ideas.flatMap(({ smartArt }) => (smartArt ? [smartArt.layoutId] : []));
		expect(layouts.length).toBeGreaterThan(0);
		for (const id of layouts) expect(id).toMatch(/hList1|vList2/u);
	});

	it('offers the other accent colours only when asked', async () => {
		const elements = [title()];
		const fills = (ideas: readonly DesignIdea[]) =>
			new Set(
				ideas.flatMap(({ elements: all, addedIds }) =>
					all.flatMap((element) =>
						element.type === 'shape' && addedIds.includes(element.id)
							? [element.shapeStyle?.fillColorRef?.scheme]
							: [],
					),
				),
			);
		expect(fills((await suggest(slide(elements))).ideas)).toEqual(new Set(['accent1']));
		const { ideas } = await suggest(slide(elements, { hasColorVariants: true }));
		expect(fills(ideas).size).toBeGreaterThan(2);
	});
});

describe('no ideas', () => {
	const shape: PptxElement = { type: 'shape', id: 's', x: 0, y: 0, width: 90, height: 90 };
	const five = ['p1', 'p2', 'p3', 'p4', 'p5'].map((id) => picture(id));
	it.each<[string, string, DesignInput]>([
		['an empty slide', 'empty', slide([])],
		['an empty placeholder', 'empty', slide([body([])])],
		['a drawn shape', 'drawnShapes', slide([title(), shape])],
		['a text box beside placeholders', 'drawnShapes', slide([title(), text('t', ['Note'])])],
		[
			'two contents',
			'tooMuchContent',
			slide([title(), body(POINTS), { ...body(POINTS), id: 'b2' }]),
		],
		['five pictures', 'tooManyPictures', slide([title(), ...five])],
		[
			'a small picture',
			'pictureTooSmall',
			slide([picture('p1')], { pictureSize: () => ({ width: 199, height: 800 }) }),
		],
		['a locked title', 'locked', slide([{ ...title(), locks: { noMove: true } }])],
		[
			'a video',
			'unsupportedContent',
			slide([title(), { ...picture('v'), type: 'media' } as PptxElement]),
		],
		[
			'text that runs down the slide',
			'unsupportedContent',
			slide([title(), { ...body(POINTS), textStyle: { textDirection: 'eaVert' } } as PptxElement]),
		],
		['a book', 'tooMuchContent', slide([title(), body(['word '.repeat(200_000), 'and more'])])],
		[
			'text for three slides',
			'noFit',
			slide([title(), body(Array.from({ length: 20 }, () => 'Many words '.repeat(30)))]),
		],
	])('says why for %s', async (_, reason, input) => {
		expect(await suggest(input)).toEqual({ ideas: [], reason, isPartial: false });
	});

	it('takes a slide of plain text boxes', async () => {
		const { ideas } = await suggest(
			slide([text('title', ['Growth'], { fontSize: 48 }), text('list', POINTS)]),
		);
		expect(families(ideas)).toContain('listSmartArt');
	});
});

describe('text on what is behind it', () => {
	const styled = (element: PptxElement, more: object): PptxElement =>
		({ ...element, ...more }) as PptxElement;
	const titleOf = ({ elements }: DesignIdea) => {
		const element = elements.find(({ id }) => id === 'title');
		if (!element || !('textSegments' in element)) throw new Error('Expected a title');
		return element;
	};

	it('keeps its colour on a fill of its own', async () => {
		const own = styled(
			text('title', ['Growth'], { fontSize: 48, color: '#FFFFFF', placeholder: 'title' }),
			{
				type: 'shape',
				shapeStyle: { fillMode: 'solid', fillColor: '#202020' },
			},
		);
		const { ideas } = await suggest(slide([own, body(POINTS)]));
		expect(ideas.length).toBeGreaterThan(0);
		// White on white by the slide's colour, but it never lies on that.
		for (const idea of ideas) expect(titleOf(idea).textSegments?.[0]?.style.color).toBe('#FFFFFF');
	});

	it('stays off coloured areas when it is painted with a gradient', async () => {
		const own = title();
		if (!('textSegments' in own)) throw new Error('Expected a title');
		const painted = styled(own, {
			textSegments: own.textSegments?.map((segment) => ({
				...segment,
				style: { ...segment.style, textFillGradient: 'linear-gradient(#000, #333)' },
			})),
		});
		const { ideas } = await suggest(slide([painted, body(POINTS)]));
		expect(ideas.length).toBeGreaterThan(0);
		for (const family of ['titleBand', 'titlePanel'] as const)
			expect(families(ideas)).not.toContain(family);
	});

	it('is not put on a shape of the layout that it was not on', async () => {
		// The text starts at 100 px; the ideas' own margin is narrower.
		const edge = {
			type: 'shape',
			id: 'layout-edge',
			x: 0,
			y: 0,
			width: 95,
			height: 720,
			shapeStyle: { fillColor: '#101010' },
		} as PptxElement;
		const input = slide([title(), body(POINTS)], { templateElements: [edge] });
		const { ideas } = await suggest(input);
		expect(ideas.length).toBeGreaterThan(0);
		for (const { elements, addedIds, smartArt } of ideas) {
			expect(elements.some(({ id }) => id === edge.id)).toBe(false);
			const areas = elements.filter(({ id }) => addedIds.includes(id));
			for (const element of elements) {
				if (addedIds.includes(element.id) || element.id === smartArt?.elementId) continue;
				const isOnArea = areas.some(
					(area) => area.x <= element.x && area.x + area.width >= element.x + element.width,
				);
				if (!isOnArea) expect(overlaps(element, edge)).toBe(false);
			}
		}
	});

	it('wraps in its new box, also when it did not before', async () => {
		const loose = text('title', ['A title that is as long as the slide is wide'], { fontSize: 40 });
		const input = slide([
			styled(loose, { textStyle: { fontSize: 40, color: '#000000', textWrap: 'none' } }),
			text('list', POINTS),
		]);
		const { ideas } = await suggest(input);
		expect(ideas.length).toBeGreaterThan(0);
		for (const idea of ideas) expect(titleOf(idea).textStyle?.textWrap).toBe('square');
	});

	it('is measured with its exact line height', async () => {
		const tall = body(POINTS);
		if (!('textSegments' in tall)) throw new Error('Expected text');
		const segments = tall.textSegments?.map((segment) => ({
			...segment,
			style: { ...segment.style, lineSpacingExactPt: 200 },
		}));
		const input = slide([title(), styled(tall, { textSegments: segments })]);
		// Three lines of 267 px do not fit on the slide; only a diagram has lines of its own.
		for (const { smartArt } of (await suggest(input)).ideas) expect(smartArt).toBeDefined();
	});
});

describe('pictures', () => {
	const cropped = (element: PptxElement | undefined) => {
		if (element?.type !== 'picture') throw new Error('Expected a picture');
		const { cropLeft = 0, cropRight = 0, cropTop = 0, cropBottom = 0 } = element;
		return { cropLeft, cropRight, cropTop, cropBottom, element };
	};

	it('are never stretched and lose at most 35% of what shows', async () => {
		for (const [width, height] of [
			[600, 400],
			[400, 600],
			[900, 300],
			[500, 500],
		] as const) {
			const size = { width: width * 2, height: height * 2 };
			const input = slide([title(), picture('p1', width, height)], { pictureSize: () => size });
			const { ideas } = await suggest(input);
			expect(ideas.length).toBeGreaterThan(0);
			for (const idea of ideas) {
				const crop = cropped(idea.elements.find(({ id }) => id === 'p1'));
				const shownX = 1 - crop.cropLeft - crop.cropRight;
				const shownY = 1 - crop.cropTop - crop.cropBottom;
				expect(shownX * shownY).toBeGreaterThanOrEqual(0.6499);
				expect((size.width * shownX) / (size.height * shownY)).toBeCloseTo(
					crop.element.width / crop.element.height,
					4,
				);
			}
		}
	});

	it('keep the author’s own crop hidden', async () => {
		const own = { ...picture('p1'), cropLeft: 0.25, cropTop: 0.1 } as PptxElement;
		const { ideas } = await suggest(slide([title(), own]));
		for (const idea of ideas) {
			const crop = cropped(idea.elements.find(({ id }) => id === 'p1'));
			expect(crop.cropLeft).toBeGreaterThanOrEqual(0.25);
			expect(crop.cropTop).toBeGreaterThanOrEqual(0.1);
			expect(crop.element.altText).toBe('Picture p1');
		}
	});

	it('leave a slide number uncovered', async () => {
		const input = slide([title(), picture('p1', 900, 900), footer()]);
		for (const idea of (await suggest(input)).ideas) expectSound(input, idea);
	});
});

describe('applying', () => {
	it('gives the added shapes real ids and is replaced by the next idea', async () => {
		const input = slide([title(), body(POINTS)]);
		const panel = (await suggest(input)).ideas.find(({ family }) => family === 'titlePanel')!;
		let next = 0;
		const applied = applyDesignIdea(panel, () => `new-${(next += 1)}`);
		expect(
			applied.filter(({ name }) => name === DESIGN_DECORATION_NAME).map(({ id }) => id),
		).toEqual(panel.addedIds.map((_, index) => `new-${index + 1}`));
		const again = await suggest(slide(applied));
		expect(again.ideas.length).toBeGreaterThan(0);
		for (const idea of again.ideas) {
			expect(idea.elements.some(({ id }) => id.startsWith('new-'))).toBe(false);
		}
	});

	it('keeps a shape the author wrote in', async () => {
		const own = {
			...text('mine', ['Note']),
			type: 'shape',
			name: DESIGN_DECORATION_NAME,
		} as PptxElement;
		expect((await suggest(slide([title(), own]))).reason).toBe('drawnShapes');
	});
});

describe('time', () => {
	it('stops at the limit with what it has', async () => {
		let clock = 0;
		const { ideas, isPartial } = await suggestDesigns(slide([title(), body(POINTS)]), {
			now: () => (clock += 5),
			pause: async () => {},
			timeLimitMs: 40,
		});
		expect(isPartial).toBe(true);
		expect(ideas.length).toBeGreaterThan(0);
		expect(ideas.length).toBeLessThan(8);
	});

	it('gives way to the page and stops when cancelled', async () => {
		const controller = new AbortController();
		let clock = 0;
		let turns = 0;
		const result = await suggestDesigns(slide([title(), body(POINTS)]), {
			signal: controller.signal,
			now: () => (clock += 5),
			pause: async () => {
				turns += 1;
				if (turns === 2) controller.abort();
			},
		});
		expect(turns).toBe(2);
		expect(result).toEqual({ ideas: [], reason: 'stopped', isPartial: true });
	});
});
