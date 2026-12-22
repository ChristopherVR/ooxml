import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import type { PptxSlide } from '../../types';
import { PptxHandler } from '../../PptxHandler';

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
