import { describe, expect, it } from 'vitest';

import { encodeBase64 } from '../../../digest/base64';
import { PptxHandler } from '../../index';
import {
	PowerPointApiError,
	PresentationSession,
	createPowerPointApi,
	objectModelTool,
	runPowerPoint,
	type RequestContext,
	type Shape,
} from '../object-model/index';
import { createTestPptxBytes } from './helpers/create-test-pptx';

const open = async (slides = 2, options = {}) =>
	new PresentationSession(await createTestPptxBytes(slides), options);
const load = (bytes: Uint8Array) => new PptxHandler().load(new Uint8Array(bytes).buffer);
const failure = async (run: Promise<unknown>): Promise<PowerPointApiError> => {
	try {
		await run;
	} catch (error) {
		if (error instanceof PowerPointApiError) return error;
		throw error;
	}
	throw new Error('Expected a failure');
};
/** Runs a batch in a new context, so its values come from the saved file. */
const read = <T>(session: PresentationSession, batch: (context: RequestContext) => Promise<T>) =>
	session.run(batch);
const firstShapes = (context: RequestContext) => context.presentation.slides.getItemAt(0).shapes;

describe('batches', () => {
	it('loads what is named and nothing else', async () => {
		const session = await open();
		await session.run(async (context) => {
			const { slides } = context.presentation;
			slides.load('items/id, items/index');
			const shapes = slides.getItemAt(0).shapes.load({ name: true, textFrame: { hasText: true } });
			const count = shapes.getCount();
			expect(() => slides.items).toThrow('load');
			expect(() => count.value).toThrow('sync');
			await context.sync();
			expect(slides.items.map((slide) => slide.index)).toEqual([0, 1]);
			expect(count.value).toBe(shapes.items.length);
			expect(shapes.items[0]?.textFrame.hasText).toBe(true);
			expect(() => shapes.items[0]?.left).toThrow('load');
			expect(JSON.stringify(slides)).toContain('"index":1');
		});
		expect(session.canUndo).toBe(false);
	});

	it('is one undo step per sync', async () => {
		const session = await open(1);
		const before = session.bytes;
		await session.run((context) => {
			firstShapes(context).addTextBox('One');
			firstShapes(context).addTextBox('Two');
		});
		const after = session.bytes;
		expect((await load(after)).slides[0]?.elements).toHaveLength(4);
		expect(session.undo()).toBe(true);
		expect(session.bytes).toBe(before);
		expect(session.canUndo).toBe(false);
		expect(session.redo()).toBe(true);
		expect(session.bytes).toBe(after);
	});

	it('names the failing call and leaves the deck as it was', async () => {
		const session = await open(1);
		const before = session.bytes;
		let added: Shape | undefined;
		await session.run(async (context) => {
			added = firstShapes(context).addTextBox('Lost');
			context.presentation.slides.getItemAt(9).delete();
			const error = await failure(context.sync());
			expect(error.code).toBe('InvalidArgument');
			expect(error.call).toBe('presentation.slides.getItemAt(9)');
			expect(error.debugInfo.errorLocation).toBe(error.call);
			added.name = 'Later';
			expect((await failure(context.sync())).message).toContain('failed');
			// The context still works after both.
			firstShapes(context).getItemAt(0).name = 'Kept';
		});
		expect((await load(session.bytes)).slides[0]?.elements[0]?.name).toBe('Kept');
		session.undo();
		expect(session.bytes).toBe(before);
	});

	it('refuses members it does not have', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const shape = firstShapes(context).getItemAt(0) as unknown as Record<string, unknown>;
			expect(() => shape['getImageAsBase64']).toThrow('not supported');
			expect(() => (shape['isDecorative'] = true)).toThrow('does not support');
			expect(() => (shape['id'] = '1')).toThrow('read-only');
			expect(() => (shape as unknown as Shape).load('creationId')).toThrow('cannot be loaded');
			expect(() => (context as unknown as Record<string, unknown>)['application']).toThrow(
				'not supported',
			);
		});
	});

	it('gives null objects for what is not there', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const { slides } = context.presentation;
			const missing = slides.getItemOrNullObject('99999');
			const child = missing.shapes.load('items/name');
			const found = slides.getItemAt(0);
			await context.sync();
			expect([missing.isNullObject, child.isNullObject, found.isNullObject]).toEqual([
				true,
				true,
				false,
			]);
			missing.moveTo(0);
			expect((await failure(context.sync())).code).toBe('ItemNotFound');
			slides.getItem('99999');
			expect((await failure(context.sync())).code).toBe('SlideNotFound');
		});
	});

	it('drops a batch over a limit whole', async () => {
		const session = await open(1, { limits: { operations: 5, textLength: 10 } });
		const before = session.bytes;
		const overrun = await failure(
			session.run((context) => {
				for (;;) firstShapes(context).addTextBox('x');
			}),
		);
		expect(overrun.code).toBe('LimitExceeded');
		await session.run(async (context) => {
			firstShapes(context).getItemAt(0).name = 'short';
			try {
				firstShapes(context).addTextBox('x'.repeat(11));
			} catch {
				// A script may go on, but the batch is lost.
			}
			expect((await failure(context.sync())).code).toBe('LimitExceeded');
		});
		expect(session.bytes).toBe(before);
	});

	it('bounds a chain of objects', async () => {
		const session = await open(1);
		const error = await failure(
			session.run((context) => {
				let range = firstShapes(context).getItemAt(0).textFrame.textRange;
				for (;;) range = range.getSubstring(0);
			}),
		);
		expect(error.code).toBe('LimitExceeded');
	});

	it('runs syncs of two contexts one after the other', async () => {
		const session = await open(1);
		await Promise.all(
			['A', 'B', 'C'].map((name) =>
				session.run((context) => void firstShapes(context).addTextBox(name)),
			),
		);
		expect((await load(session.bytes)).slides[0]?.elements).toHaveLength(5);
	});
});

describe('slides', () => {
	it('adds, moves and deletes slides and keeps their ids', async () => {
		const session = await open(2);
		await session.run(async (context) => {
			const { slides } = context.presentation;
			slides.add();
			const added = slides.getItemAt(2);
			added.tags.add('kind', 'new');
			added.load('id');
			await context.sync();
			added.moveTo(0);
			slides.getItemAt(1).delete();
			slides.load('items/id');
			await context.sync();
			expect(slides.items).toHaveLength(2);
			expect(slides.items[0]?.id).toBe(added.id);
			const again = slides.getItem(added.id).tags.getItem('KIND').load('value');
			await context.sync();
			expect(again.value).toBe('new');
		});
	});

	it('uses the layout and master asked for', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const masters = context.presentation.slideMasters.load('items/id, items/layouts/items/id');
			await context.sync();
			const layouts = masters.items[0]?.layouts.items ?? [];
			const last = layouts.at(-1);
			context.presentation.slides.add({ layoutId: last?.id ?? '', index: 0 });
			const added = context.presentation.slides.getItemAt(0);
			added.layout.load('id');
			await context.sync();
			expect(added.layout.id).toBe(last?.id);
			context.presentation.slides.add({ layoutId: 'ppt/slideLayouts/none.xml' });
			expect((await failure(context.sync())).code).toBe('ItemNotFound');
		});
	});

	it('inserts slides of another deck', async () => {
		const source = encodeBase64(await createTestPptxBytes(3));
		for (const formatting of ['KeepSourceFormatting', 'UseDestinationTheme']) {
			const session = await open(1);
			const masters = (await load(session.bytes)).slideMasters?.length ?? 0;
			await session.run((context) =>
				context.presentation.insertSlidesFromBase64(source, { formatting }),
			);
			const deck = await load(session.bytes);
			expect(deck.slides).toHaveLength(4);
			expect(deck.slideMasters?.length).toBe(
				formatting === 'UseDestinationTheme' ? masters : masters + 1,
			);
			const error = await failure(
				session.run((context) =>
					context.presentation.insertSlidesFromBase64(source, { sourceSlideIds: ['1'] }),
				),
			);
			expect(error.code).toBe('SlideNotFound');
		}
	});
});

describe('shapes', () => {
	it('keeps what it sets on a new shape', async () => {
		const session = await open(1);
		await session.run((context) => {
			const shape = firstShapes(context).addGeometricShape('RoundRectangle', {
				left: 10,
				top: 20,
				width: 144,
				height: 72,
			});
			shape.set({ name: 'Card', rotation: -90, altTextDescription: 'A card' });
			shape.fill.setSolidColor('orange');
			shape.fill.transparency = 0.25;
			shape.lineFormat.set({ color: '#112233', weight: 2, dashStyle: 'RoundDot' });
			shape.adjustments.set(0, 0.3);
			shape.tags.add('role', 'card');
		});
		await read(session, async (context) => {
			const shapes = firstShapes(context).load(
				'name, left, top, width, height, rotation, altTextDescription, type, fill, lineFormat',
			);
			await context.sync();
			const card = shapes.items.find((shape) => shape.name === 'Card');
			if (!card) throw new Error('No card');
			const adjustment = card.adjustments.get(0);
			const tag = card.tags.getItem('Role').load();
			await context.sync();
			expect(card.toJSON()).toMatchObject({
				left: 10,
				top: 20,
				width: 144,
				height: 72,
				rotation: 270,
				altTextDescription: 'A card',
				type: 'GeometricShape',
				fill: { foregroundColor: '#FFA500', type: 'Solid' },
				lineFormat: { color: '#112233', weight: 2, dashStyle: 'RoundDot', visible: true },
			});
			expect(card.fill.transparency).toBeCloseTo(0.25, 3);
			expect(adjustment.value).toBeCloseTo(0.3, 5);
			expect([tag.key, tag.value]).toEqual(['ROLE', 'card']);
		});
	});

	it('keeps a move of less than a pixel', async () => {
		const session = await open(1);
		const add = { left: 10, top: 20, width: 144, height: 72 };
		await session.run((context) => {
			firstShapes(context).addGeometricShape('Rectangle', add).name = 'Card';
		});
		const card = async (left?: number) =>
			read(session, async (context) => {
				const shapes = firstShapes(context).load('name, left');
				await context.sync();
				const shape = shapes.items.find(({ name }) => name === 'Card')!;
				if (left !== undefined) shape.left = left;
				return shape.left;
			});
		expect(await card()).toBe(10);
		await card(10.1);
		expect(await card()).toBeCloseTo(10.1, 5);
	});

	it('reads an angle in degrees', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const pie = firstShapes(context).addGeometricShape('Pie');
			pie.adjustments.set(1, 180);
			const angle = pie.adjustments.get(1);
			await context.sync();
			expect(angle.value).toBe(180);
		});
		const pie = (await load(session.bytes)).slides[0]?.elements.at(-1);
		expect(pie).toMatchObject({ shapeAdjustments: { adj2: 10_800_000 } });
	});

	it('does not give the tags of a deleted shape to a new one', async () => {
		const session = await open(1);
		await session.run((context) => {
			firstShapes(context).addTextBox('Old').tags.add('T', '1');
		});
		await session.run(async (context) => {
			firstShapes(context).getItemAt(2).delete();
			const next = firstShapes(context).addTextBox('New');
			const count = next.tags.getCount();
			await context.sync();
			expect(count.value).toBe(0);
		});
	});

	it('deletes a shape it tagged in the same batch', async () => {
		const session = await open(1);
		await session.run((context) => {
			const shape = firstShapes(context).addTextBox('Gone');
			shape.tags.add('T', '1');
			shape.delete();
		});
		expect((await load(session.bytes)).slides[0]?.elements).toHaveLength(2);
	});

	it('changes the stacking order and refuses unknown options', async () => {
		const session = await open(1);
		await session.run(async (context) => {
			const shapes = firstShapes(context);
			const top = shapes.addLine('Elbow', { left: 0, top: 0, width: 50, height: 50 });
			top.setZOrder('SendToBack');
			top.load('zOrderPosition, type');
			await context.sync();
			expect([top.zOrderPosition, top.type]).toEqual([0, 'Line']);
			shapes.addTextBox('x', { color: 'red' } as never);
			expect((await failure(context.sync())).code).toBe('NotSupported');
		});
	});
});

describe('text ranges', () => {
	const box = (context: RequestContext) => firstShapes(context).getItemAt(2);
	const withText = async (text: string) => {
		const session = await open(1);
		await session.run((context) => void firstShapes(context).addTextBox(text));
		return session;
	};

	it.each([
		['Hello world', 6, 5, 'there', 'Hello there'],
		['One\nTwo\nThree', 2, 3, '-', 'On-wo\nThree'],
		['One\nTwo', 4, 0, 'A\nB', 'One\nA\nBTwo'],
		['One\nTwo', 0, 3, '', '\nTwo'],
		['One\vTwo', 3, 1, ' ', 'One Two'],
		['', 0, 0, 'New\vline', 'New\vline'],
	])('replaces part of %j', async (text, start, length, value, expected) => {
		const session = await withText(text);
		await session.run((context) => {
			box(context).textFrame.textRange.getSubstring(start, length).text = value;
		});
		await read(session, async (context) => {
			const range = box(context).textFrame.textRange.load('text, length');
			await context.sync();
			expect(range.text).toBe(expected);
			expect(range.length).toBe(expected.length);
		});
	});

	it('formats the characters of a range only', async () => {
		const session = await withText('Hello world');
		await session.run((context) => {
			const range = box(context).textFrame.textRange.getSubstring(6);
			range.font.set({ bold: true, color: '#FF0000', size: 24, underline: 'Wavy' });
			range.text = 'everyone';
			range.font.italic = true;
		});
		await read(session, async (context) => {
			const all = box(context).textFrame.textRange;
			const [head, tail] = [all.getSubstring(0, 6), all.getSubstring(6)];
			for (const range of [all, head, tail]) range.load('text, font');
			await context.sync();
			expect(all.text).toBe('Hello everyone');
			expect(all.font.bold).toBeNull();
			expect([head.font.bold, head.font.italic]).toEqual([false, false]);
			expect(tail.font.toJSON()).toMatchObject({
				bold: true,
				italic: true,
				color: '#FF0000',
				size: 24,
				underline: 'Wavy',
			});
		});
	});

	it('aligns and lists the paragraphs a range touches', async () => {
		const session = await withText('One\nTwo\nThree');
		await session.run((context) => {
			const range = box(context).textFrame.textRange.getSubstring(5, 1);
			range.paragraphFormat.horizontalAlignment = 'Right';
			range.paragraphFormat.bulletFormat.visible = true;
		});
		await read(session, async (context) => {
			const all = box(context).textFrame.textRange;
			const ranges = [all.getSubstring(0, 3), all.getSubstring(4, 3), all.getSubstring(8)];
			for (const range of ranges)
				range.load(
					'text, paragraphFormat/horizontalAlignment, paragraphFormat/bulletFormat/visible',
				);
			await context.sync();
			expect(ranges.map((range) => range.text)).toEqual(['One', 'Two', 'Three']);
			expect(ranges.map((range) => range.paragraphFormat.horizontalAlignment)).toEqual([
				'Left',
				'Right',
				'Left',
			]);
			expect(ranges.map((range) => range.paragraphFormat.bulletFormat.visible)).toEqual([
				false,
				true,
				false,
			]);
		});
	});

	it('keeps the text frame settings', async () => {
		const session = await withText('Text');
		const frame = {
			leftMargin: 10,
			topMargin: 5,
			verticalAlignment: 'MiddleCentered',
			wordWrap: false,
			autoSizeSetting: 'AutoSizeNone',
		};
		await session.run((context) => box(context).textFrame.set(frame));
		await read(session, async (context) => {
			const saved = box(context).textFrame.load(Object.keys(frame));
			await context.sync();
			expect(saved.toJSON()).toMatchObject(frame);
			saved.textRange.text = 'bad \u0001';
			expect((await failure(context.sync())).code).toBe('InvalidArgument');
		});
	});
});

describe('tables', () => {
	it('keeps cell text, borders, margins, fill and font', async () => {
		const session = await open(1);
		await session.run((context) => {
			const table = firstShapes(context)
				.addTable(2, 2, {
					values: [
						['a', 'b'],
						['c', 'd'],
					],
				})
				.getTable();
			const cell = table.getCellOrNullObject(0, 0);
			cell.text = 'A';
			cell.set({ horizontalAlignment: 'Center', verticalAlignment: 'Middle' });
			cell.borders.right.set({ color: '#FF0000', weight: 3, dashStyle: 'Dash' });
			cell.margins.left = 12;
			cell.fill.setSolidColor('#00FF00');
			cell.font.set({ bold: true, size: 20 });
		});
		await read(session, async (context) => {
			const table = firstShapes(context).getItemAt(2).getTable().load('values, rowCount');
			const cell = table.getCellOrNullObject(0, 0);
			cell.load('text, horizontalAlignment, verticalAlignment, borders/right, margins, fill, font');
			const neighbour = table.getCellOrNullObject(0, 1).borders.left.load('color, weight');
			await context.sync();
			expect(table.values).toEqual([
				['A', 'b'],
				['c', 'd'],
			]);
			expect(cell.toJSON()).toMatchObject({
				text: 'A',
				horizontalAlignment: 'Center',
				verticalAlignment: 'Middle',
				borders: { right: { color: '#FF0000', weight: 3, dashStyle: 'Dash' } },
				margins: { left: 12, right: 7.2 },
				fill: { foregroundColor: '#00FF00', type: 'Solid' },
				font: { bold: true, size: 20 },
			});
			expect([neighbour.color, neighbour.weight]).toEqual(['#FF0000', 3]);
			cell.font.underline = 'Wavy';
			expect((await failure(context.sync())).code).toBe('NotSupported');
		});
	});
});

describe('custom XML and requirement sets', () => {
	it('stores parts on the presentation and on a slide', async () => {
		const session = await open(1);
		const xml = '<d xmlns="urn:example">1</d>';
		await session.run(async (context) => {
			const { presentation } = context;
			const part = presentation.customXmlParts.add(xml).load('id, namespaceUri');
			presentation.slides.getItemAt(0).customXmlParts.add(xml);
			await context.sync();
			expect(part.namespaceUri).toBe('urn:example');
			const scoped = presentation.customXmlParts.getByNamespace('urn:example');
			const found = scoped.getOnlyItem();
			found.setXml(xml.replace('1', '2'));
			const text = found.getXml();
			await context.sync();
			expect(text.value).toContain('2');
			presentation.customXmlParts.getItem(part.id).delete();
			const none = scoped.getOnlyItemOrNullObject();
			const onSlide = presentation.slides.getItemAt(0).customXmlParts.getCount();
			await context.sync();
			expect([none.isNullObject, onSlide.value]).toEqual([true, 1]);
			presentation.customXmlParts.add('<!DOCTYPE d><d xmlns="urn:x"/>');
			await failure(context.sync());
		});
	});

	it('claims only a covered set', async () => {
		const session = await open(1);
		const bare = createPowerPointApi(session);
		expect(bare.isSetSupported('PowerPointApi', '1.1')).toBe(false);
		await expect(bare.createPresentation()).rejects.toThrow('not supported');
		const hosted = createPowerPointApi(session, { createPresentation: async () => undefined });
		expect(hosted.isSetSupported('PowerPointApi', '1.1')).toBe(true);
		expect(hosted.isSetSupported('PowerPointApi', '1.2')).toBe(false);
		expect(hosted.GeometricShapeType['roundRectangle']).toBe('RoundRectangle');
		expect(hosted.ConnectorType.straight).toBe('Straight');
	});

	it('runs as an automation tool', async () => {
		const bytes = await createTestPptxBytes(1);
		const tool = objectModelTool({
			name: 'rename_first',
			description: 'Rename the first shape',
			input: {},
			run: async (context) => {
				firstShapes(context).getItemAt(0).name = 'First';
				return { renamed: true };
			},
		});
		const result = await tool.run(bytes, {});
		expect(result).toMatchObject({ renamed: true, outputExtension: '.pptx' });
		expect((await runPowerPoint(bytes, () => 1)).bytes).toBeUndefined();
	});
});
