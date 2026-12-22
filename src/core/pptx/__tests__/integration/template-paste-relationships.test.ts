/**
 * What is pasted among a slide's inherited shapes is written into the layout or master, and its
 * relationships with it: they are never left as ids of the slide it was copied from.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { findSharedOwnedParts } from '../../../opc/part-ownership';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import { duplicateSlide } from '../../core/builders/sdk/slide-operations';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';

const CHARTS = new Uint8Array(
	readFileSync(fileURLToPath(new URL('../fixtures/e2e/chart-data-fidelity.pptx', import.meta.url))),
);

const LOGO =
	'<p:sp><p:nvSpPr><p:cNvPr id="900" name="Logo"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
	'<a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>' +
	'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>';

const relationshipsOf = async (zip: JSZip, part: string) =>
	parseRelationships(await zip.file(relationshipsPartFor(part))?.async('string'));

/** The chart deck with a shape of its own on every layout, which slides then inherit. */
async function withLayoutArtwork(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(CHARTS);
	for (const path of Object.keys(zip.files)) {
		if (!/^ppt\/slideLayouts\/[^/]+\.xml$/u.test(path)) continue;
		const xml = await zip.file(path)!.async('string');
		zip.file(path, xml.replace('</p:spTree>', `${LOGO}</p:spTree>`));
	}
	return zip.generateAsync({ type: 'uint8array' });
}

async function open(bytes: Uint8Array = CHARTS) {
	const handler = new PptxHandler();
	const data = await handler.load(bytes.slice().buffer as ArrayBuffer);
	const slide = data.slides.find(({ elements }) => elements.some(({ type }) => type === 'chart'))!;
	return { handler, data, slide, layout: slide.layoutPath! };
}

function pasteInherited(slide: PptxSlide, element: PptxElement, id: string): PptxElement {
	const copy = { ...structuredClone(element), id } as PptxElement;
	delete copy.shapeId;
	slide.elements.push(copy);
	slide.isDirty = true;
	return copy;
}

describe('relationships of shapes pasted into a layout or master from a slide', () => {
	it.each(['layout', 'master'] as const)(
		'gives a pasted chart its own part on the %s',
		async (to) => {
			const { handler, data, slide, layout } = await open();
			const chart = slide.elements.find(({ type }) => type === 'chart')!;
			pasteInherited(slide, chart, `${to}-pasted`);
			const zip = await JSZip.loadAsync(await handler.save(data.slides));

			const master = [...(await relationshipsOf(zip, layout)).values()].find(({ type }) =>
				type.endsWith('/slideMaster'),
			)!;
			const part = to === 'layout' ? layout : resolvePartPath(layout, master.target);
			const charts = [...(await relationshipsOf(zip, part)).values()].filter(({ type }) =>
				type.endsWith('/chart'),
			);
			expect(charts).toHaveLength(1);
			const copied = resolvePartPath(part, charts[0]!.target);
			expect(zip.file(copied)).not.toBeNull();
			expect(copied).not.toBe(chart.type === 'chart' && chart.chartData?.chartPartPath);
			expect(await zip.file(part)!.async('string')).toContain(`r:id="${charts[0]!.id}"`);
			expect(await findSharedOwnedParts(zip)).toStrictEqual([]);
		},
	);

	it('writes the pasted shape once over repeated saves', async () => {
		const { handler, data, slide, layout } = await open();
		pasteInherited(
			slide,
			slide.elements.find(({ type }) => type === 'chart')!,
			'layout-pasted',
		);
		await handler.save(data.slides);
		slide.isDirty = true;
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		const xml = await zip.file(layout)!.async('string');
		expect(xml.match(/<p:graphicFrame>/gu)).toHaveLength(1);
		const charts = [...(await relationshipsOf(zip, layout)).values()].filter(({ type }) =>
			type.endsWith('/chart'),
		);
		expect(charts).toHaveLength(1);
	});

	it('puts the link of an inherited shape on the layout, and keeps ids and links external', async () => {
		const { handler, data, slide, layout } = await open(await withLayoutArtwork());
		const text = data.slides
			.flatMap(({ elements }) => elements)
			.find((element) => element.type === 'text' || element.type === 'shape')!;
		const address = 'https://example.com/template-link';
		const pasted = pasteInherited(slide, text, 'layout-link');
		pasted.actionClick = { url: address };
		const zip = await JSZip.loadAsync(await handler.save(data.slides));

		const link = [...(await relationshipsOf(zip, layout)).values()].find(
			({ target }) => target === address,
		);
		expect(link?.mode).toBe('External');
		expect(await zip.file(layout)!.async('string')).toContain(`r:id="${link!.id}"`);
		const onSlide = [...(await relationshipsOf(zip, slide.id)).values()];
		expect(onSlide.some(({ target }) => target === address)).toBe(false);
	});
});

describe('undo and redo of a shape pasted into a layout, across saves', () => {
	/** Every `p:graphicFrame` of the layout, as [shape id, x offset, relationship id]. */
	const framesOf = (xml: string) =>
		(xml.match(/<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/gu) ?? []).map((frame) => [
			/<p:cNvPr[^>]*\bid="(\d+)"/u.exec(frame)?.[1],
			Number(/<a:off x="(-?\d+)"/u.exec(frame)?.[1]),
			/r:id="([^"]+)"/u.exec(frame)?.[1],
		]);

	async function session() {
		const opened = await open(await withLayoutArtwork());
		const { handler, data, slide, layout } = opened;
		const chart = slide.elements.find(({ type }) => type === 'chart')!;
		const own = slide.elements;
		const pasted = { ...structuredClone(chart), id: 'layout-pasted' } as PptxElement;
		delete pasted.shapeId;
		const show = (...inherited: PptxElement[]) => {
			slide.elements = [...own, ...inherited];
			slide.isDirty = true;
		};
		const save = async () => {
			const bytes = await handler.save(data.slides);
			const zip = await JSZip.loadAsync(bytes);
			expect(await findSharedOwnedParts(zip)).toStrictEqual([]);
			const xml = await zip.file(layout)!.async('string');
			const ids = [...xml.matchAll(/<p:cNvPr[^>]*\bid="(\d+)"/gu)].map((match) => match[1]);
			expect(new Set(ids).size).toBe(ids.length);
			expect(xml).toContain('name="Logo"');
			const relationships = await relationshipsOf(zip, layout);
			for (const [, , id] of framesOf(xml)) {
				const target = relationships.get(String(id));
				expect(target && zip.file(resolvePartPath(layout, target.target))).toBeTruthy();
			}
			const charts = [...relationships.values()].filter(({ type }) => type.endsWith('/chart'));
			return { bytes, xml, frames: framesOf(xml), charts: charts.length };
		};
		const moved = { ...pasted, x: pasted.x + 100 } as PptxElement;
		return { ...opened, chart, pasted, moved, show, save };
	}

	it('saves the undone and the redone position, once, on the same shape id', async () => {
		const { pasted, moved, show, save } = await session();
		show(moved);
		const first = await save();
		show(pasted);
		const undone = await save();
		show(moved);
		const redone = await save();
		expect(first.frames).toHaveLength(1);
		expect(undone.frames).toHaveLength(1);
		expect(redone.frames).toHaveLength(1);
		expect(undone.frames[0]![0]).toBe(first.frames[0]![0]);
		expect(redone.frames[0]![0]).toBe(first.frames[0]![0]);
		expect(undone.frames[0]![1]).toBeLessThan(Number(first.frames[0]![1]));
		expect(redone.frames[0]![1]).toBe(first.frames[0]![1]);
	});

	it('takes a snapshot without the saved markup for the same shape', async () => {
		const { pasted, moved, show, save } = await session();
		const snapshot = structuredClone(pasted);
		show(moved);
		await save();
		show(snapshot);
		expect((await save()).frames).toHaveLength(1);
		const held = await save();
		show(structuredClone(snapshot));
		const again = await save();
		expect(again.frames).toStrictEqual(held.frames);
		expect(again.charts).toBe(held.charts);
	});

	it('leaves the shape it was copied from alone when an id was taken', async () => {
		const { slide, show, save } = await session();
		const logo = slide.elements.find(({ id, width }) => id.startsWith('layout-') && width === 100)!;
		const copy = { ...structuredClone(logo), id: 'layout-logo-copy', x: 40 } as PptxElement;
		delete copy.shapeId;
		show({ ...copy, x: 80 } as PptxElement);
		await save();
		show(copy);
		const { xml } = await save();
		const offsets = [...xml.matchAll(/name="Logo"[\s\S]*?<a:off x="(\d+)"/gu)].map((m) => m[1]);
		expect(offsets).toStrictEqual(['0', String(40 * 9525)]);
	});

	it('removes a paste that was undone after a save, and brings it back on redo', async () => {
		const { pasted, show, save } = await session();
		show(pasted);
		expect((await save()).frames).toHaveLength(1);
		show();
		expect((await save()).frames).toHaveLength(0);
		show(pasted);
		expect((await save()).frames).toHaveLength(1);
	});

	it('keeps a saved paste when the inherited shapes are left out or handed out again', async () => {
		const left = await session();
		left.show(left.pasted);
		await left.save();
		left.slide.elements = left.slide.elements.filter(({ id }) => !id.startsWith('layout-'));
		expect((await left.save()).frames).toHaveLength(1);

		const again = await session();
		again.show(again.pasted);
		await again.save();
		await again.handler.getTemplateElementsForSlide(again.slide.id);
		again.show();
		expect((await again.save()).frames).toHaveLength(1);
	});

	it('keeps the paint order of the other pasted shapes when one of them is removed', async () => {
		const { slide, pasted, show, save } = await session();
		const logo = slide.elements.find(({ id, width }) => id.startsWith('layout-') && width === 100)!;
		const copyAt = (id: string, x: number) => {
			const copy = { ...structuredClone(logo), id, x } as PptxElement;
			delete copy.shapeId;
			return copy;
		};
		const [back, front] = [copyAt('layout-back', 40), copyAt('layout-front', 80)];
		const orderOf = (xml: string) =>
			[...xml.matchAll(/name="Logo"[\s\S]*?<a:off x="(\d+)"|<p:(graphicFrame)>/gu)].map(
				([, x, frame]) => frame ?? Number(x) / 9525,
			);
		// One save each, so that the file holds the order they were pasted in.
		show(back);
		await save();
		show(back, pasted);
		await save();
		show(back, pasted, front);
		expect(orderOf((await save()).xml)).toStrictEqual([0, 40, 'graphicFrame', 80]);
		show(pasted, front);
		expect(orderOf((await save()).xml)).toStrictEqual([0, 'graphicFrame', 80]);
		expect(orderOf((await save()).xml)).toStrictEqual([0, 'graphicFrame', 80]);
	});

	it('holds the shape once for a duplicated slide that shows it too', async () => {
		const { data, slide, pasted, show, save } = await session();
		const inherited = slide.elements.filter(({ id }) => id.startsWith('layout-'));
		const own = slide.elements.filter((element) => !inherited.includes(element));
		show(pasted);
		const first = await save();
		// The editors keep the ids of inherited shapes on a duplicate; only its own get new ones.
		const duplicate = duplicateSlide({ ...slide, elements: own }, data.slides.length + 1);
		duplicate.elements = [
			...structuredClone(inherited),
			...duplicate.elements,
			structuredClone(pasted),
		];
		data.slides.push(duplicate);
		expect((await save()).frames).toStrictEqual(first.frames);

		show({ ...pasted, x: pasted.x + 100 } as PptxElement);
		const moved = await save();
		expect(moved.frames).toHaveLength(1);
		expect(moved.frames[0]![1]).toBeGreaterThan(Number(first.frames[0]![1]));

		// Gone from one slide only: the other still shows it.
		show();
		expect((await save()).frames).toStrictEqual(moved.frames);
	});

	it('opens the saved file with one shape that edits in place', async () => {
		const { moved, show, save } = await session();
		show(moved);
		const { bytes, frames } = await save();
		const next = await open(new Uint8Array(bytes));
		const shape = next.slide.elements.find(
			({ id, type }) => type === 'chart' && id.startsWith('layout-'),
		)!;
		next.slide.elements = next.slide.elements.map((element) =>
			element === shape ? ({ ...shape, x: shape.x + 10 } as PptxElement) : element,
		);
		const zip = await JSZip.loadAsync(await next.handler.save(next.data.slides));
		const after = framesOf(await zip.file(next.layout)!.async('string'));
		expect(after).toHaveLength(1);
		expect(after[0]![0]).toBe(frames[0]![0]);
		expect(after[0]![1]).toBeGreaterThan(Number(frames[0]![1]));
	});

	it('gives a chart copied inside the layout a part of its own', async () => {
		const { moved, show, save } = await session();
		show(moved);
		const { bytes } = await save();
		const next = await open(new Uint8Array(bytes));
		const chart = next.slide.elements.find(
			({ id, type }) => type === 'chart' && id.startsWith('layout-'),
		)!;
		pasteInherited(next.slide, chart, 'layout-second');
		const zip = await JSZip.loadAsync(await next.handler.save(next.data.slides));
		const frames = framesOf(await zip.file(next.layout)!.async('string'));
		expect(frames).toHaveLength(2);
		expect(frames[0]![2]).not.toBe(frames[1]![2]);
		expect(await findSharedOwnedParts(zip)).toStrictEqual([]);
	});
});
