import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { expect, it } from 'vitest';
import * as Y from 'yjs';

import { findSharedOwnedParts } from '../../../opc/part-ownership';
import { duplicateElement } from '../../core/builders/sdk/slide-operations';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { readSlidesFromYDoc, type YDocLike } from './collaboration-sync';

const source = readFileSync(
	path.join(__dirname, '../../__tests__/fixtures/e2e/chart-data-fidelity.pptx'),
);
const factories = {
	createArray: () => new Y.Array(),
	createMap: () => new Y.Map(),
	createText: () => new Y.Text(),
};

async function open(bytes: Uint8Array = source) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(Uint8Array.from(bytes).buffer);
	return { handler, slides };
}
function charts(slide: PptxSlide) {
	return slide.elements.filter((e) => e.type === 'chart');
}
const editor = (doc: Y.Doc) => doc as unknown as YDocLike;

function pasteChart(sourceSlide: PptxSlide, index: number, destination: PptxSlide, value: number) {
	const copy = duplicateElement(charts(sourceSlide)[index]!);
	if (copy.type !== 'chart') throw new Error('Missing chart');
	copy.chartData!.series[0]!.values[0] = value;
	destination.elements.push(copy);
	return copy;
}

it('keeps a pasted chart editable when a peer has already saved the source slide deletion', async () => {
	const owner = await open();
	const peer = await open();
	const room = new Y.Doc();
	const other = new Y.Doc();
	try {
		const original = charts(owner.slides[0]!)[0]!.chartData!;
		const destination = owner.slides[1]!;
		const existing = charts(destination)[0]!.chartData!;
		// Both slides use rId2 for different charts.
		expect(original.chartRelationshipId).toBe(existing.chartRelationshipId);
		expect(original.chartPartPath).not.toBe(existing.chartPartPath);
		const copy = pasteChart(owner.slides[0]!, 0, destination, 987654);
		reconcileSlidesInYDoc(owner.slides, editor(room), factories);
		await owner.handler.save(owner.slides);
		expect(copy.chartData!.chartPartPath).toBe(original.chartPartPath);
		reconcileSlidesInYDoc(owner.slides, editor(room), factories);
		Y.applyUpdate(other, Y.encodeStateAsUpdate(room));

		const incoming = readSlidesFromYDoc(editor(other));
		charts(incoming[1]!)[1]!.chartData!.series[0]!.values[0] = 123456;
		const result = await peer.handler.save(incoming);
		expect(await findSharedOwnedParts(await JSZip.loadAsync(result))).toEqual([]);
		const reopened = await open(result);
		const [first, second] = charts(reopened.slides[1]!);
		expect(first!.chartData!.series[0]!.values).toEqual(existing.series[0]!.values);
		expect(second!.chartData!.series[0]!.values[0]).toBe(123456);
		expect(charts(reopened.slides[0]!)[0]!.chartData!.series[0]!.values).toEqual(
			original.series[0]!.values,
		);
		reconcileSlidesInYDoc(incoming, editor(other), factories);
		Y.applyUpdate(room, Y.encodeStateAsUpdate(other));

		// The owner removes slide 1 while the peer makes another copy of its chart.
		const latest = readSlidesFromYDoc(editor(room));
		latest.shift();
		reconcileSlidesInYDoc(latest, editor(room), factories);
		await owner.handler.save(latest);
		pasteChart(incoming[1]!, 1, incoming[2]!, 999777);
		reconcileSlidesInYDoc(incoming, editor(other), factories);
		Y.applyUpdate(room, Y.encodeStateAsUpdate(other));

		const extra = await owner.handler.save(readSlidesFromYDoc(editor(room)));
		const zip = await JSZip.loadAsync(extra);
		expect(zip.file('ppt/slides/slide1.xml')).toBeNull();
		expect(zip.file('ppt/slides/_rels/slide1.xml.rels')).toBeNull();
		expect(await findSharedOwnedParts(zip)).toEqual([]);
		const end = await open(extra);
		expect(charts(end.slides[1]!).at(-1)!.chartData!.series[0]!.values[0]).toBe(999777);
		expect(charts(end.slides[0]!)[1]!.chartData!.series[0]!.values[0]).toBe(123456);
	} finally {
		room.destroy();
		other.destroy();
	}
}, 30000);
