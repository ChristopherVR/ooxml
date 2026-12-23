import { describe, expect, it } from 'vitest';

import type { PptxData, PptxElement } from '../../../index';
import { ManageHyperlinksSchema } from '../../schemas/hyperlink-schemas';
import { manageHyperlinks, type ManageHyperlinksParams } from '../../tools/hyperlink-tools';
import type { ToolContext } from '../../types';

function deck() {
	const box = { x: 0, y: 0, width: 40, height: 20 };
	const elements = [
		{ ...box, id: 'box', type: 'shape', shapeType: 'rect' },
		{ ...box, id: 'words', type: 'text', text: 'Read the manual or the notes', textStyle: {} },
	] as PptxElement[];
	const slides = [elements, [], []].map((items, index) => ({
		id: `slide-${index}`,
		rId: `rId${index + 2}`,
		slideNumber: index + 1,
		elements: items,
	}));
	const ctx = {
		pptxData: { width: 960, height: 540, slides } as unknown as PptxData,
	} as ToolContext;
	const run = (params: Omit<ManageHyperlinksParams, 'slideIndex'>) =>
		manageHyperlinks(ctx, { slideIndex: 0, ...params });
	return { run, elements, list: () => run({ action: 'list' }).result.hyperlinks };
}

describe('manageHyperlinks', () => {
	it('links elements and words, and lists both', () => {
		const { run, elements, list } = deck();
		run({ action: 'set', elementId: 'box', url: 'https://a.example/', actionType: 'url' });
		expect(elements[0]!.actionClick).toEqual({ url: 'https://a.example/' });
		run({ action: 'set', elementId: 'box', tooltip: 'Tip' });
		run({ action: 'set', elementId: 'box', trigger: 'hover', actionType: 'nextSlide' });
		run({ action: 'set', elementId: 'words', text: 'manual', url: 'https://m.example/' });
		run({ action: 'set', elementId: 'words', text: 'notes', targetSlideIndex: 2 });
		expect(list()).toEqual([
			{ elementId: 'box', trigger: 'click', url: 'https://a.example/', tooltip: 'Tip' },
			{ elementId: 'box', trigger: 'hover', actionType: 'ppaction://hlinkshowjump?jump=nextslide' },
			{ elementId: 'words', trigger: 'click', text: 'manual', url: 'https://m.example/' },
			{
				elementId: 'words',
				trigger: 'click',
				text: 'notes',
				targetSlideIndex: 2,
				actionType: 'ppaction://hlinksldjump',
			},
		]);
		expect((elements[1] as { text?: string }).text).toBe('Read the manual or the notes');
	});

	it('removes the link of an element or of words', () => {
		const { run, list } = deck();
		run({ action: 'set', elementId: 'box', targetSlideIndex: 1 });
		run({ action: 'set', elementId: 'words', text: 'the manual', url: 'https://m.example/' });
		run({ action: 'remove', elementId: 'words', text: 'manual' });
		expect(list()!.map(({ text, targetSlideIndex }) => [text, targetSlideIndex])).toEqual([
			[undefined, 1],
			['the ', undefined],
		]);
		run({ action: 'remove', elementId: 'words', text: 'the ' });
		run({ action: 'remove', elementId: 'box' });
		expect(list()).toEqual([]);
	});

	it('refuses links that lead nowhere', () => {
		const { run, list } = deck();
		const refused: Partial<ManageHyperlinksParams>[] = [
			{},
			{ url: 'www.example.com' },
			{ url: 'javascript:alert(1)' },
			{ url: 'ppaction://program' },
			{ actionType: 'url' },
			{ actionType: 'slide' },
			{ targetSlideIndex: 9 },
			{ elementId: 'gone', url: 'https://a.example/' },
			{ elementId: 'words', text: 'missing', url: 'https://a.example/' },
			{ elementId: 'words', text: 'the', actionType: 'nextSlide' },
			{ elementId: 'words', text: 'the', trigger: 'hover', url: 'https://a.example/' },
		];
		for (const params of refused)
			expect(() => run({ action: 'set', elementId: 'box', ...params })).toThrow(Error);
		expect(list()).toEqual([]);
	});

	it('bounds its text', () => {
		const accepts = (more: object) =>
			ManageHyperlinksSchema.safeParse({
				filePath: 'deck.pptx',
				slideIndex: 0,
				action: 'set',
				elementId: 'box',
				...more,
			}).success;
		expect(accepts({ url: 'https://a.example/', tooltip: 'Tip', text: 'words' })).toBe(true);
		expect(accepts({ url: 'x'.repeat(4_097) })).toBe(false);
		expect(accepts({ tooltip: 'x'.repeat(1_025) })).toBe(false);
		expect(accepts({ text: '' })).toBe(false);
	});
});
