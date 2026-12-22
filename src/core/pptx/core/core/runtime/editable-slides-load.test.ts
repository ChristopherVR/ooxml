import { readFileSync } from 'node:fs';

import { describe, expect, it, vi } from 'vitest';

import type { PptxSlide } from '../../types';
import { PptxHandler } from '../../PptxHandler';
import type { PptxDeckOutline, PptxDeckSettings } from '../types';

function deck(path: string): ArrayBuffer {
	const bytes = readFileSync(new URL(`../../../__tests__/fixtures/${path}`, import.meta.url));
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

const FIXTURE = 'e2e/adlam-webfont.pptx';

describe('PptxHandler.load editableSlides', () => {
	it('saves an edit made in place to a slide before the load resolved', async () => {
		const handler = new PptxHandler();
		const arrived: PptxSlide[] = [];
		const data = await handler.load(deck(FIXTURE), {
			editableSlides: true,
			onSlideLoaded: ({ slide }) => {
				const held = slide as PptxSlide;
				arrived.push(held);
				// The strictest case: the host edits the very object the parser handed over.
				if (arrived.length === 1) held.backgroundColor = '#123456';
			},
		});
		try {
			expect(data.slides.map((slide) => slide.id)).toEqual(arrived.map((slide) => slide.id));
			const bytes = await handler.save(arrived);
			const reopened = new PptxHandler();
			try {
				const saved = await reopened.load(bytes.slice().buffer as ArrayBuffer);
				expect(saved.slides[0]?.backgroundColor?.toLowerCase()).toBe('#123456');
			} finally {
				reopened.dispose();
			}
		} finally {
			handler.dispose();
		}
	});

	it('keeps the parts of slides nobody edited, though they arrived without warnings', async () => {
		const handler = new PptxHandler();
		const arrived: PptxSlide[] = [];
		const original = deck(FIXTURE);
		await handler.load(original, {
			editableSlides: true,
			onSlideLoaded: ({ slide }) => void arrived.push(slide as PptxSlide),
		});
		const plain = new PptxHandler();
		try {
			const data = await plain.load(original);
			const [progressive, whole] = await Promise.all([
				handler.save(arrived),
				plain.save(data.slides),
			]);
			const { default: JSZip } = await import('jszip');
			const [a, b] = await Promise.all([JSZip.loadAsync(progressive), JSZip.loadAsync(whole)]);
			for (const { id } of data.slides) {
				expect(await a.file(id)?.async('string')).toBe(await b.file(id)?.async('string'));
			}
		} finally {
			plain.dispose();
			handler.dispose();
		}
	});

	it('refuses to save or export while slides are still parsing', async () => {
		const handler = new PptxHandler();
		const refusals: Promise<unknown>[] = [];
		const data = await handler.load(deck(FIXTURE), {
			editableSlides: true,
			onSlideLoaded: ({ slide }) => {
				refusals.push(
					expect(handler.save([slide as PptxSlide])).rejects.toThrow(/not finished loading/u),
				);
			},
		});
		try {
			await Promise.all(refusals);
			expect(refusals.length).toBeGreaterThan(0);
			expect((await handler.save(data.slides)).byteLength).toBeGreaterThan(0);
		} finally {
			handler.dispose();
		}
	});
});

/** Four slides, the first and last of them in a section, with a document title. */
async function sectionedDeck(): Promise<ArrayBuffer> {
	const { handler, createSlide } = await PptxHandler.create({
		title: 'Four',
		initialSlideCount: 0,
	});
	const plain = await handler.save(
		[1, 2, 3, 4].map((number) =>
			createSlide('Blank')
				.addText(`Slide ${number}`, { x: 50, y: 50, width: 400, height: 60 })
				.build(),
		),
	);
	handler.dispose();
	const editor = new PptxHandler();
	try {
		const { slides } = await editor.load(plain.slice().buffer as ArrayBuffer);
		const idOf = (index: number): string => slides[index]!.slideId!;
		const bytes = await editor.save(slides, {
			sections: [
				{ id: '{11111111-1111-4111-8111-111111111111}', name: 'Rest', slideIds: [1, 2].map(idOf) },
				{ id: '{22222222-2222-4222-8222-222222222222}', name: 'Ends', slideIds: [0, 3].map(idOf) },
			],
		});
		return bytes.slice().buffer as ArrayBuffer;
	} finally {
		editor.dispose();
	}
}

/** A load that stops at the third slide, with the two slides before it handed over for editing. */
async function brokenLoad(editableSlides = true) {
	const handler = new PptxHandler();
	const arrived: PptxSlide[] = [];
	const failure = await handler
		.load(await sectionedDeck(), {
			editableSlides,
			onSlideLoaded: ({ slide, index }) => {
				if (index === 2) throw new Error('Slide 3 is damaged.');
				arrived.push(slide as PptxSlide);
			},
		})
		.catch((error: unknown) => error);
	return { handler, arrived, failure };
}

describe('the deck around slides that are still parsing', () => {
	it('names every slide and hands over the settings the load resolves with', async () => {
		const handler = new PptxHandler();
		const outlines: (PptxDeckOutline | undefined)[] = [];
		try {
			const data = await handler.load(await sectionedDeck(), {
				editableSlides: true,
				onSlideLoaded: ({ outline }) => void outlines.push(outline),
			});
			expect(outlines[0]!.slides).toEqual(
				data.slides.map(({ rId, slideId }) => ({ rId, slideId })),
			);
			const { settings } = outlines[0]!;
			expect(settings.sections?.map((section) => section.name)).toEqual(['Rest', 'Ends']);
			for (const key of Object.keys(settings) as (keyof PptxDeckSettings)[]) {
				expect(settings[key]).toEqual(data[key]);
			}
		} finally {
			handler.dispose();
		}
	});

	it('says nothing of them to a host that only shows the slides', async () => {
		const handler = new PptxHandler();
		const outline = vi.fn();
		await handler.load(await sectionedDeck(), {
			onSlideLoaded: (progress) => void outline(progress.outline),
		});
		handler.dispose();
		expect(outline).toHaveBeenCalledWith(undefined);
		expect(outline).not.toHaveBeenCalledWith(expect.anything());
	});
});

describe('a copy of the slides that loaded before the load failed', () => {
	it('holds the edited slides and no others', async () => {
		const { handler, arrived, failure } = await brokenLoad();
		try {
			expect(failure).toBeInstanceOf(Error);
			expect(arrived).toHaveLength(2);
			arrived[0]!.backgroundColor = '#123456';
			await expect(handler.save(arrived)).rejects.toThrow(/before saving/u);
			const bytes = await handler.save(arrived, { incompleteCopy: true });
			const reopened = new PptxHandler();
			const copy = await reopened.load(bytes.slice().buffer as ArrayBuffer);
			expect(copy.slides).toHaveLength(2);
			expect(copy.slides[0]!.backgroundColor?.toLowerCase()).toBe('#123456');
			expect(copy.slides[1]!.elements.at(-1)).toMatchObject({ text: 'Slide 2' });
			reopened.dispose();
		} finally {
			handler.dispose();
		}
	});

	it('is refused while the slides still parse', async () => {
		const handler = new PptxHandler();
		const refusals: Promise<unknown>[] = [];
		await handler.load(await sectionedDeck(), {
			editableSlides: true,
			onSlideLoaded: ({ slide }) => {
				refusals.push(
					expect(handler.save([slide as PptxSlide], { incompleteCopy: true })).rejects.toThrow(
						/not finished loading/u,
					),
				);
			},
		});
		await Promise.all(refusals);
		expect(refusals).toHaveLength(4);
		handler.dispose();
	});

	it('survives a slide or shape limit when the slides may have been edited', async () => {
		for (const editableSlides of [true, false]) {
			const handler = new PptxHandler();
			const arrived: PptxSlide[] = [];
			const failure = await handler
				.load(await sectionedDeck(), {
					editableSlides,
					limits: { maxShapes: 2 },
					onSlideLoaded: ({ slide }) => void arrived.push(slide as PptxSlide),
				})
				.catch((error: unknown) => error);
			expect(failure).toBeInstanceOf(Error);
			const copy = handler.save(arrived, { incompleteCopy: true });
			if (editableSlides) {
				expect(arrived.length).toBeGreaterThan(0);
				expect((await copy).byteLength).toBeGreaterThan(0);
			} else {
				await expect(copy).rejects.toThrow();
			}
			handler.dispose();
		}
	});
});
