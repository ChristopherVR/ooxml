import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { PptxHandler, PresentationBuilder, moveLayout } from '../../index';
import { NS, elements, parseXml, relAttr } from '../../../xml';

function layoutIds(xml: string): Map<string, string> {
	const root = parseXml(xml).documentElement!;
	const list = elements(root).find(
		(node) => node.namespaceURI === NS.p && node.localName === 'sldLayoutIdLst',
	)!;
	return new Map(elements(list).map((node) => [relAttr(node, 'id')!, node.getAttribute('id')!]));
}

describe('PowerPoint layout gallery order', () => {
	it('moves layouts both ways without changing layout identifiers or slide relationships', async () => {
		const { handler, data, createSlide } = await PresentationBuilder.create();
		data.slides.push(createSlide('Blank').build());
		const master = data.slideMasters![0]!;
		const initial = master.layoutPaths!;
		const chosen = initial.at(-1)!;
		const originalSlideLayout = data.slides[0]!.layoutPath;
		const before = await JSZip.loadAsync(await handler.save(data.slides), { checkCRC32: true });

		const moved = await moveLayout(handler, data, chosen, 1);
		expect(moved.ok).toBe(true);
		if (!moved.ok) return;
		const newOrder = [chosen, ...initial.slice(0, -1)];
		expect(moved.data.slideMasters![0]!.layoutPaths).toEqual(newOrder);
		expect(moved.data.layoutOptions!.map((item) => item.path)).toEqual(newOrder);
		expect(moved.data.slides[0]!.layoutPath).toBe(originalSlideLayout);

		const output = await moved.handler.save(moved.data.slides);
		const reopened = await new PptxHandler().load(Uint8Array.from(output).buffer);
		expect(reopened.slideMasters![0]!.layoutPaths).toEqual(newOrder);
		const after = await JSZip.loadAsync(output, { checkCRC32: true });
		const idsBefore = layoutIds(await before.file(master.path)!.async('string'));
		const idsAfter = layoutIds(await after.file(master.path)!.async('string'));
		expect(idsAfter).toEqual(idsBefore);
		expect([...idsAfter.keys()]).toEqual([
			...Array.from(idsBefore.keys()).slice(-1),
			...Array.from(idsBefore.keys()).slice(0, -1),
		]);
		for (const part of initial) {
			expect(await after.file(part)!.async('string')).toBe(
				await before.file(part)!.async('string'),
			);
		}
		const slideRels = 'ppt/slides/_rels/slide1.xml.rels';
		expect(await after.file(slideRels)!.async('string')).toBe(
			await before.file(slideRels)!.async('string'),
		);

		const restored = await moveLayout(moved.handler, moved.data, chosen, initial.length);
		expect(restored.ok).toBe(true);
		if (restored.ok) expect(restored.data.slideMasters![0]!.layoutPaths).toEqual(initial);
	});

	it('rejects bad positions and unknown layouts and leaves an unchanged position alone', async () => {
		const { handler, data } = await PresentationBuilder.create();
		const initial = data.slideMasters![0]!.layoutPaths!;
		const first = initial[0]!;
		for (const bad of [0, 1.5, NaN, initial.length + 1]) {
			expect(await moveLayout(handler, data, first, bad)).toEqual({
				ok: false,
				reason: 'invalidPosition',
			});
		}
		expect(await moveLayout(handler, data, 'missing', 1)).toEqual({
			ok: false,
			reason: 'notFound',
		});
		const unchanged = await moveLayout(handler, data, first, 1);
		expect(unchanged).toEqual({ ok: true, handler, data });
		expect(data.slideMasters![0]!.layoutPaths).toBe(initial);
	});
});
