import { describe, expect, it } from 'vitest';

import { PptxHandler, type PptxElement } from '../../index';
import {
	PresentationSession,
	createPowerPointApi,
	type HyperlinkAddOptions,
	type RequestContext,
} from '../object-model/index';
import { createTestPptxBytes } from './helpers/create-test-pptx';

const slide = (context: RequestContext, index = 0) => context.presentation.slides.getItemAt(index);
const ITEMS = 'items/address, items/screenTip, items/type';

/** A deck whose first slide has a rectangle and a text box, and their ids. */
async function withText(text: string) {
	const session = new PresentationSession(await createTestPptxBytes(2));
	const [box, words] = await session.run(async (context) => {
		const { shapes } = slide(context);
		const added = [
			shapes.addGeometricShape('Rectangle', { left: 10, top: 10, width: 50, height: 50 }),
			shapes.addTextBox(text, { left: 100, top: 10, width: 200, height: 50 }),
		];
		for (const shape of added) shape.load('id');
		await context.sync();
		return added.map(({ id }) => id);
	});
	const range = (context: RequestContext) =>
		slide(context).shapes.getItem(words!).textFrame.textRange;
	const shape = (context: RequestContext) => slide(context).shapes.getItem(box!);
	return { session, range, shape };
}

/** The links of the first slide of the saved file: type, address, tip, and shape name or text. */
const linksOf = (session: PresentationSession) =>
	session.run(async (context) => {
		const links = slide(context).hyperlinks.load(ITEMS);
		await context.sync();
		const targets = links.items.map((link) => ({
			shape: link.getLinkedShapeOrNullObject().load('name'),
			range: link.getLinkedTextRangeOrNullObject().load('text'),
		}));
		await context.sync();
		return links.items.map(({ type, address, screenTip }, index) => {
			const { shape, range } = targets[index]!;
			expect(shape.isNullObject).toBe(!range.isNullObject);
			return [type, address, screenTip, shape.isNullObject ? range.text : shape.name];
		});
	});

describe('hyperlinks', () => {
	it('links a shape and words, and finds the links again in the saved file', async () => {
		const { session, range, shape } = await withText('Read the manual now');
		await session.run(async (context) => {
			const link = shape(context).setHyperlink({
				address: 'https://example.com/a?b=1&c=2',
				screenTip: 'Go "there"',
			});
			link.load('address, screenTip, type');
			slide(context).hyperlinks.add(range(context).getSubstring(9, 6), {
				address: 'mailto:help@example.com',
			});
			await context.sync();
			expect([link.type, link.address, link.screenTip]).toEqual([
				'Shape',
				'https://example.com/a?b=1&c=2',
				'Go "there"',
			]);
		});
		expect(await linksOf(session)).toEqual([
			['Shape', 'https://example.com/a?b=1&c=2', 'Go "there"', 'Rectangle 3'],
			['TextRange', 'mailto:help@example.com', '', 'manual'],
		]);
		session.undo();
		expect(await linksOf(session)).toEqual([]);
	});

	it('changes and removes links and keeps the text', async () => {
		const { session, range, shape } = await withText('Read the manual now');
		await session.run(async (context) => {
			shape(context).setHyperlink({ address: 'https://a.example/', screenTip: 'A' });
			range(context).setHyperlink({ address: 'https://b.example/' });
		});
		await session.run(async (context) => {
			const inText = range(context).getSubstring(0, 4).hyperlinks;
			const all = slide(context).hyperlinks;
			const count = inText.getCount();
			all.getItemAt(0).address = 'https://c.example/';
			inText.getItemAt(0).screenTip = 'B';
			await context.sync();
			expect(count.value).toBe(1);
		});
		expect(await linksOf(session)).toEqual([
			['Shape', 'https://c.example/', 'A', 'Rectangle 3'],
			['TextRange', 'https://b.example/', 'B', 'Read the manual now'],
		]);
		// New words of a link leave the rest of it.
		await session.run(async (context) => {
			range(context).getSubstring(0, 4).setHyperlink({ address: 'https://d.example/' });
			shape(context).setHyperlink({ address: 'https://e.example/' }).delete();
		});
		expect(await linksOf(session)).toEqual([
			['TextRange', 'https://d.example/', '', 'Read'],
			['TextRange', 'https://b.example/', 'B', ' the manual now'],
		]);
		await session.run(async (context) => {
			const links = slide(context).hyperlinks.load('items');
			await context.sync();
			for (const link of links.items) {
				link.delete();
				link.delete();
			}
		});
		expect(await linksOf(session)).toEqual([]);
		await session.run(async (context) => {
			const text = range(context).load('text');
			await context.sync();
			expect(text.text).toBe('Read the manual now');
		});
	});

	it('makes one link of each paragraph, line breaks included', async () => {
		const { session, range } = await withText('One\vtwo\nthree');
		await session.run(async (context) => {
			range(context).setHyperlink({ address: 'https://a.example/' });
		});
		expect((await linksOf(session)).map(([, , , text]) => text)).toEqual(['One\vtwo', 'three']);
	});

	it('lists links to slides without an address, and no programs, in groups too', async () => {
		const handler = new PptxHandler();
		const { slides } = await handler.load((await createTestPptxBytes(3)).slice().buffer);
		const box = (id: string, actionClick: PptxElement['actionClick']) =>
			({
				id,
				type: 'shape',
				shapeType: 'rect',
				x: 0,
				y: 0,
				width: 9,
				height: 9,
				actionClick,
			}) as const;
		slides[0]!.elements = [
			box('jump', { action: 'ppaction://hlinksldjump', targetSlideIndex: 1, tooltip: 'Next' }),
			box('program', { action: 'ppaction://program', url: 'C:\\tool.exe' }),
			{
				id: 'group',
				type: 'group',
				x: 0,
				y: 0,
				width: 9,
				height: 9,
				children: [box('inside', { url: 'https://inside.example/' })],
			},
		] as PptxElement[];
		const session = new PresentationSession(new Uint8Array(await handler.save(slides)));
		expect((await linksOf(session)).map((link) => link.slice(0, 3))).toEqual([
			['Shape', '', 'Next'],
			['Shape', 'https://inside.example/', ''],
		]);
		await session.run(async (context) => {
			slide(context).hyperlinks.getItemAt(0).address = 'https://was-slide.example/';
		});
		const saved = await new PptxHandler().load(session.bytes.slice().buffer);
		const { url, action, targetSlideIndex } = saved.slides[0]!.elements[0]!.actionClick!;
		expect([url, action, targetSlideIndex]).toEqual([
			'https://was-slide.example/',
			undefined,
			undefined,
		]);
	});

	it('refuses what is not an address, and targets that are not on the slide', async () => {
		const { session, range, shape } = await withText('Text');
		const refuses = (edit: (context: RequestContext) => void) =>
			expect(session.run(async (context) => edit(context))).rejects.toMatchObject({
				code: 'InvalidArgument',
			});
		for (const address of [
			'',
			'javascript:alert(1)',
			' java\tscript:alert(1)',
			'ppaction://program',
			'slide1.xml',
			'www.example.com',
			'C:\\tool.exe',
			'https://a b.example/',
			`https://${'a'.repeat(5_000)}.example/`,
		])
			await refuses((context) => shape(context).setHyperlink({ address }));
		const address = 'https://a.example/';
		await refuses((context) => shape(context).setHyperlink({} as HyperlinkAddOptions));
		await refuses((context) =>
			shape(context).setHyperlink({ address, target: '_blank' } as HyperlinkAddOptions),
		);
		await refuses((context) =>
			shape(context).setHyperlink({ address, screenTip: 'x'.repeat(2_000) }),
		);
		await refuses((context) => range(context).getSubstring(1, 0).setHyperlink({ address }));
		await refuses((context) => slide(context, 1).hyperlinks.add(shape(context), { address }));
		await refuses((context) => slide(context, 1).hyperlinks.add(range(context), { address }));
		await refuses((context) => slide(context).hyperlinks.getItemAt(0).delete());
		expect(await linksOf(session)).toEqual([]);
	});

	it('names the types of links', async () => {
		const { HyperlinkType } = createPowerPointApi(
			new PresentationSession(await createTestPptxBytes(1)),
		);
		expect(HyperlinkType).toEqual({ shape: 'Shape', textRange: 'TextRange' });
	});
});
