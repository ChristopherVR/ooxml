import { expect, it } from 'vitest';

import { openPdf } from '../../pdf';
import { IDENTITY, type LinkItem, type TextItem } from '../../pdf/write';
import { writePptxPdfPages } from './write-pages';

const capture = {
	kind: 'text',
	matrix: IDENTITY,
	clips: [],
	alpha: 1,
	text: 'Captured',
	x: 12,
	baseline: 34,
	width: 80,
	size: 20,
	family: 'Arial',
	color: { r: 0, g: 0, b: 0, a: 1 },
	bold: false,
	italic: false,
} satisfies TextItem;

it('keeps links and bookmarks aligned when a captured slide is unavailable', async () => {
	const progress: number[][] = [];
	const { bytes } = await writePptxPdfPages({
		data: {
			width: 960,
			height: 540,
			widthEmu: 12192000,
			heightEmu: 6858000,
			slides: [
				{
					name: 'First',
					elements: [
						{
							type: 'text',
							id: 'link',
							x: 12,
							y: 20,
							width: 50,
							height: 40,
							actionClick: { targetSlideIndex: 2 },
						},
					],
				},
				{ name: 'Skipped' },
				{ name: 'Last' },
			],
		},
		indexes: [0, 1, 2],
		onProgress: (done, total) => progress.push([done, total]),
		prepareSlide: async (index) => (index === 1 ? undefined : { items: [capture] }),
	});
	const pdf = await openPdf(bytes);
	const first = await pdf.page(0);
	expect(first).toMatchObject({ width: 960, height: 540 });
	expect(first.spans[0]?.text).toBe('Captured');
	expect(first.links).toEqual([expect.objectContaining({ page: 1 })]);
	expect(pdf.outline.map(({ title }) => title)).toEqual(['First', 'Last']);
	expect(progress).toEqual([
		[0, 3],
		[1, 3],
		[2, 3],
		[3, 3],
	]);
});

it('discards a slide when export is cancelled while preparing the capture', async () => {
	const controller = new AbortController();
	await expect(
		writePptxPdfPages({
			data: { width: 320, height: 240, slides: [{}] },
			indexes: [0],
			signal: controller.signal,
			onSlideRendered: () => {
				throw new Error('A cancelled capture must never paint');
			},
			prepareSlide: async () => {
				controller.abort();
				return { items: [capture] };
			},
		}),
	).rejects.toMatchObject({ name: 'AbortError' });
});

it('maps captured text ranges through the scene transform and the exported slide order', async () => {
	const items: LinkItem[] = [
		'https://example.com/range',
		'ppaction://hlinksldjump?slideIndex=2',
		'ppaction://hlinksldjump?slideIndex=1',
		'javascript:alert(1)',
		'//other-host.example',
	].map((url, index) => ({
		kind: 'link',
		matrix: [0, 1, -1, 0, 50 + 20 * index, 10],
		clips: [],
		alpha: 1,
		url,
		rect: [3, 4, 13, 8],
	}));
	const { bytes } = await writePptxPdfPages({
		data: { width: 320, height: 240, slides: [{}, {}, {}] },
		indexes: [0, 2],
		prepareSlide: async (index) => ({ items: index === 0 ? [capture, ...items] : [capture] }),
	});
	const page = await (await openPdf(bytes)).page(0);
	expect(page.links).toEqual([
		expect.objectContaining({ uri: 'https://example.com/range' }),
		expect.objectContaining({ page: 1 }),
	]);
	expect(page.links[0]).toMatchObject({ x: 31.5, y: 9.75, width: 3, height: 7.5 });
});

it('keeps the four transformed corners of a diagonal text link', async () => {
	const link: LinkItem = {
		kind: 'link',
		matrix: [1, 1, -1, 1, 100, 40],
		clips: [],
		alpha: 1,
		url: 'https://example.com/diagonal',
		rect: [0, 0, 20, 10],
	};
	const { bytes, pages } = await writePptxPdfPages({
		data: { width: 320, height: 240, slides: [{}] },
		indexes: [0],
		prepareSlide: async () => ({ items: [link] }),
	});
	expect(pages[0]?.annotations[0]).toMatchObject({
		rect: [67.5, 127.5, 90, 150],
		quadPoints: [75, 150, 90, 135, 67.5, 142.5, 82.5, 127.5],
	});
	expect(new TextDecoder().decode(bytes)).toContain(
		'/QuadPoints [75 150 90 135 67.5 142.5 82.5 127.5]',
	);
});

it('writes repeated custom show slides as separate pages in the authored order', async () => {
	const visited: number[] = [];
	const { bytes } = await writePptxPdfPages({
		data: { width: 320, height: 240, slides: [{}, {}, {}, {}] },
		indexes: [3, 0, 3],
		preserveRepeatedSlides: true,
		prepareSlide: async (index) => {
			visited.push(index);
			return { items: [capture] };
		},
	});
	expect(visited).toEqual([3, 0, 3]);
	expect((await openPdf(bytes)).pageCount).toBe(3);
});
