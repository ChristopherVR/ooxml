// @vitest-environment jsdom
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import { loadDocx, createDocument, type ReviewDisplayMode } from 'ooxml-core/docx';
import { createPrintLayoutController } from './print-layout-view';

describe('Original formatting in Print Layout', () => {
	for (const [area, name] of [
		['review-formatting', 'bold'],
		['review-formatting', 'multiple'],
		['review-paragraph-formatting', 'multiple'],
	])
		it(`matches native ${area} ${name} before appearance without changing the current model`, async () => {
			const load = async (suffix: string) =>
				loadDocx(
					new Uint8Array(
						await readFile(resolve('../core/docx/__fixtures__', area!, `${name}-${suffix}.docx`)),
					),
				);
			const before = (await load('before')).model;
			const current = (await load('tracked')).model;
			const source = structuredClone(current);
			vi.useFakeTimers();
			let mode: ReviewDisplayMode = 'all';
			const controller = createPrintLayoutController(
				document.createElement('div'),
				() => {},
				undefined,
				undefined,
				() => mode,
			);
			const renderedPages = () => controller.pageElements().map((page) => page.outerHTML);
			try {
				controller.scheduleRelayout(before);
				vi.runAllTimers();
				const expected = renderedPages();
				expect(expected.length).toBeGreaterThan(0);
				controller.scheduleRelayout(current);
				vi.runAllTimers();
				const final = renderedPages();
				expect(final).not.toEqual(expected);
				mode = 'original';
				controller.scheduleRelayout(current);
				vi.runAllTimers();
				expect(renderedPages()).toEqual(expected);
				expect(current).toEqual(source);
				mode = 'final';
				controller.scheduleRelayout(current);
				vi.runAllTimers();
				expect(renderedPages()).toEqual(final);
			} finally {
				controller.disconnect();
				vi.useRealTimers();
			}
		});

	it('reports missing history and keeps current content rendered', () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p',
				align: 'center',
				markRevision: { id: 'mark', kind: 'insert', author: 'Ada' },
				formatRevision: { id: '7', kind: 'paragraphChange', author: 'Ada' },
				runs: [
					{
						text: 'Text',
						bold: true,
						formatRevision: { id: '8', kind: 'formatChange', author: 'Ada' },
					},
					{ text: 'Added', revision: { id: '9', kind: 'insert', author: 'Ada' } },
				],
			},
		];
		vi.useFakeTimers();
		const print = vi.spyOn(window, 'print').mockImplementation(() => {});
		const controller = createPrintLayoutController(
			document.createElement('div'),
			() => {},
			undefined,
			undefined,
			() => 'original',
		);
		try {
			controller.scheduleRelayout(model);
			vi.runAllTimers();
			expect(controller.element.textContent).toContain('Text');
			expect(controller.element.textContent).not.toContain('Added');
			expect(
				controller
					.approximations()
					.filter((message) => message.startsWith('Original formatting unavailable')),
			).toHaveLength(2);
			expect(controller.approximations()).toContain(
				'Print Layout retains revised paragraph marks; merging them for review display is not yet supported.',
			);
			const note = vi.fn();
			controller.print(model, note);
			expect(note).toHaveBeenCalledTimes(3);
			expect(print).toHaveBeenCalledOnce();
		} finally {
			controller.disconnect();
			print.mockRestore();
			vi.useRealTimers();
		}
	});
});
