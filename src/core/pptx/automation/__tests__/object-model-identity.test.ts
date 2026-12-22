/** Objects a script still holds must not come to stand for something added later. */
import { describe, expect, it } from 'vitest';

import { encodeBase64 } from '../../../digest/base64';
import { openZip } from '../../../opc/zip-limits';
import {
	PowerPointApiError,
	PresentationSession,
	type RequestContext,
	type Slide,
} from '../object-model/index';
import { PRESENTATION_PART } from '../package/part-owner';
import { createTestPptxBytes } from './helpers/create-test-pptx';

const open = async (slides = 2, options = {}) =>
	new PresentationSession(await createTestPptxBytes(slides), options);
const shapesOf = (context: RequestContext) => context.presentation.slides.getItemAt(0).shapes;
const codeOf = (run: Promise<unknown>) =>
	run.then(
		() => 'no error',
		(error: unknown) => (error instanceof PowerPointApiError ? error.code : String(error)),
	);

describe('object identity', () => {
	it('does not let a deleted shape stand for a new one', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const first = shapesOf(context).addTextBox('One');
			await context.sync();
			first.delete();
			await context.sync();
			const second = shapesOf(context).addTextBox('Two');
			await context.sync();
			first.delete();
			second.load('name');
			await context.sync();
			expect(second.isNullObject).toBe(false);
		});
	});

	it('does not let a deleted slide stand for a new one', async () => {
		const session = await open(2);
		await session.run(async (context) => {
			const { slides } = context.presentation;
			slides.load('items/id');
			await context.sync();
			const last = slides.items[1] as Slide;
			last.delete();
			slides.add();
			await context.sync();
			last.delete();
			const count = slides.getCount();
			await context.sync();
			expect(count.value).toBe(2);
		});
	});

	it('does not let a slide deleted in the batch stand for an inserted one', async () => {
		const session = await open(2);
		const source = encodeBase64(await createTestPptxBytes(1));
		await session.run(async (context) => {
			const { slides } = context.presentation;
			const last = slides.getItemAt(1);
			last.delete();
			context.presentation.insertSlidesFromBase64(source);
			last.delete();
			const count = slides.getCount();
			await context.sync();
			expect(count.value).toBe(2);
		});
	});

	it('gives a slide added after an undo a name of its own', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const { slides } = context.presentation;
			slides.add();
			const undone = slides.getItemAt(1);
			await context.sync();
			expect(session.undo()).toBe(true);
			slides.add();
			await context.sync();
			undone.delete();
			const count = slides.getCount();
			await context.sync();
			expect(count.value).toBe(2);
		});
	});

	it('keeps the objects of slides that stay through an undo', async () => {
		const session = await open(2);
		await session.run(async (context) => {
			const slide = context.presentation.slides.getItemAt(1);
			slide.moveTo(0);
			await context.sync();
			session.undo();
			slide.load('index');
			await context.sync();
			expect(slide.index).toBe(1);
		});
	});

	it('reads the position and the id of a new slide in any order', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const { slides } = context.presentation;
			slides.add();
			slides.load('items/id, items/index');
			await context.sync();
			expect(slides.items.map(({ index }) => index)).toEqual([0, 1]);
			expect(new Set(slides.items.map(({ id }) => id)).size).toBe(2);
			const again = slides.getItem(slides.items[1]?.id ?? '');
			again.load('index');
			await context.sync();
			expect(again.index).toBe(1);
		});
	});

	it('refuses a presentation whose slides share an id', async () => {
		const zip = await openZip(await createTestPptxBytes(2));
		const xml = (await zip.file(PRESENTATION_PART)?.async('string')) ?? '';
		const id = /<p:sldId\b[^>]*?\sid="(\d+)"/u.exec(xml)?.[1];
		zip.file(PRESENTATION_PART, xml.replace(/(<p:sldId\b[^>]*?\sid=")\d+"/gu, `$1${id}"`));
		const session = new PresentationSession(await zip.generateAsync({ type: 'uint8array' }));
		expect(
			await codeOf(session.run((context) => context.presentation.slides.getItemAt(1).delete())),
		).toBe('InvalidOperation');
	});
});

describe('limits of a batch', () => {
	it('counts the table cells it creates and reads', async () => {
		const creating = await open(1, { limits: { createdCells: 10 } });
		expect(
			await codeOf(
				creating.run((context) => {
					shapesOf(context).addTable(2, 3);
					shapesOf(context).addTable(2, 3);
				}),
			),
		).toBe('LimitExceeded');
		expect(creating.canUndo).toBe(false);
		const reading = await open(1, { limits: { loadedValues: 10 } });
		expect(
			await codeOf(
				reading.run((context) => {
					shapesOf(context).addTable(4, 4).getTable().load('values');
				}),
			),
		).toBe('LimitExceeded');
	});

	it('counts the presentations it inserts together', async () => {
		const source = encodeBase64(await createTestPptxBytes(1));
		const session = await open(1, { limits: { batchPackageLength: source.length * 1.5 } });
		expect(
			await codeOf(
				session.run((context) => {
					context.presentation.insertSlidesFromBase64(source);
					context.presentation.insertSlidesFromBase64(source);
				}),
			),
		).toBe('LimitExceeded');
	});
});
