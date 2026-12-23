/** A chart keeps the formats of its axes, series and gridlines when the deck is in a shared session. */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { expect, it } from 'vitest';
import * as Y from 'yjs';

import { joinRoom } from '../../__tests__/helpers/package-collaboration';
import { PptxHandler } from '../../core/PptxHandler';
import { REMOTE_VALUE_REJECTED } from './collaboration-remote-values';

const FIXTURES = path.resolve(__dirname, '../../__tests__/fixtures/e2e');

it('saves the charts of a shared deck as they were, without a notice', async () => {
	const bytes = Uint8Array.from(readFileSync(path.join(FIXTURES, 'chart-data-fidelity.pptx')));
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.buffer);
	const [doc, join] = [new Y.Doc(), new Y.Doc()];
	const shared = joinRoom(slides, doc, join).slides;
	const formats = shared.flatMap(({ elements }) =>
		elements.flatMap((element) =>
			element.type === 'chart' ? Object.keys(element.chartData?.elementFormats ?? {}) : [],
		),
	);
	expect(formats).toEqual(expect.arrayContaining(['axis:0', 'series:0', 'majorGridlines:1']));

	const before = await JSZip.loadAsync(bytes);
	const after = await JSZip.loadAsync(await handler.save(shared));
	const charts = Object.keys(before.files).filter((name) =>
		/^ppt\/charts\/chart[^/]*\.xml$/u.test(name),
	);
	expect(charts.length).toBeGreaterThan(0);
	for (const name of charts)
		expect(await after.file(name)!.async('string'), name).toBe(
			await before.file(name)!.async('string'),
		);
	expect(handler.getCompatibilityWarnings().map(({ code }) => code)).not.toContain(
		REMOTE_VALUE_REJECTED,
	);
	doc.destroy();
	join.destroy();
}, 30_000);
