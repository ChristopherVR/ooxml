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
import { setPptxCustomXmlPart } from '../package/owner-custom-xml';
import { PRESENTATION_PART, readSlideParts } from '../package/part-owner';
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

	it('names the placeholders of a layout applied between two reads', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const slide = context.presentation.slides.getItemAt(0);
			const box = slide.shapes.addTextBox('One').load('id');
			await context.sync();
			box.delete();
			const { layouts } = context.presentation.slideMasters.getItemAt(0);
			layouts.load('items/id');
			await context.sync();
			for (const layout of layouts.items) {
				const before = slide.shapes.load('items/id');
				slide.applyLayout(layout);
				const after = context.presentation.slides.getItemAt(0).shapes.load('items/id');
				await context.sync();
				const ids = after.items.map(({ id }) => id);
				expect(new Set(ids).size).toBe(ids.length);
				expect(ids).not.toContain(box.id);
				expect(before.items.length).toBeLessThanOrEqual(ids.length);
			}
		});
	});

	it('still finds a custom xml part that became a copy with its own id', async () => {
		const xml = (value: string) => `<d xmlns="urn:example">${value}</d>`;
		const zip = await openZip(
			(await setPptxCustomXmlPart(await createTestPptxBytes(2), xml('1'), 0)).bytes,
		);
		const [first, second] = await readSlideParts(zip);
		const relsOf = (part = '') => part.replace('slides/', 'slides/_rels/') + '.rels';
		const entry = /<Relationship [^>]*customXml"[^>]*>/u.exec(
			(await zip.file(relsOf(first?.part))?.async('string')) ?? '',
		)?.[0];
		const rels = (await zip.file(relsOf(second?.part))?.async('string')) ?? '';
		zip.file(
			relsOf(second?.part),
			rels.replace(
				'</Relationships>',
				`${entry?.replace(/Id="[^"]+"/u, 'Id="rIdXml"')}</Relationships>`,
			),
		);
		const session = new PresentationSession(await zip.generateAsync({ type: 'uint8array' }));
		await session.run(async (context) => {
			const parts = (index: number) => context.presentation.slides.getItemAt(index).customXmlParts;
			const mine = parts(1).load('items/id');
			const other = parts(0).load('items/id');
			await context.sync();
			const part = mine.items[0]!;
			const id = part.id;
			expect(other.items[0]?.id).toBe(id);
			part.setXml(xml('2'));
			await context.sync();
			part.load('id');
			const [own, theirs] = [part.getXml(), other.items[0]!.getXml()];
			await context.sync();
			expect(part.id).not.toBe(id);
			expect([own.value, theirs.value]).toEqual([xml('2'), xml('1')]);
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

	it('counts the presentations it inserts as saves', async () => {
		const source = encodeBase64(await createTestPptxBytes(1));
		const session = await open(1, { limits: { saves: 2 } });
		const insert = (times: number) =>
			codeOf(
				session.run((context) => {
					for (let i = 0; i < times; i++) context.presentation.insertSlidesFromBase64(source);
				}),
			);
		expect(await insert(3)).toBe('LimitExceeded');
		expect(await insert(2)).toBe('no error');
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
