import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

// The painter's state is shared on globalThis by every copy of `chart-engine.ts`; each test starts
// from a fresh, unloaded one and puts the suite's back afterwards.
const KEY = Symbol.for('ooxml-core.docx.chartPainter.v1');
const store = globalThis as typeof globalThis & Record<symbol, unknown>;
let saved: unknown;

beforeEach(() => {
	saved = store[KEY];
	delete store[KEY];
	vi.resetModules();
});
afterEach(() => {
	delete store[KEY];
	if (saved) Object.defineProperty(store, KEY, { value: saved, configurable: true });
	vi.resetModules();
});

const fixture = (name: string) =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__', name)));

describe('the Word chart painter loads only for a document with a chart', () => {
	it('a blank document loads, lays out and saves without it', async () => {
		const docx = await import('./index');
		const { adaptDocumentModel } = await import('./layout/adapter');
		const bytes = await docx.saveDocx(docx.createDocument());
		const loaded = await docx.loadDocx(bytes);
		adaptDocumentModel(loaded.model);
		await docx.saveDocx(loaded.model);
		expect(docx.docxChartPainterReady()).toBe(false);
	});

	it('a document with a chart loads it before the first layout', async () => {
		const docx = await import('./index');
		const loaded = await docx.loadDocx(fixture('chart.docx'));
		expect(docx.docxChartPainterReady()).toBe(true);
		const chart = docx.chartsIn(loaded.model.blocks)[0];
		expect(docx.paintDocxChart(chart, 400, 300).svg).toContain('<svg');
	});

	it('a chart met before the painter shows its frame, then repaints', async () => {
		const docx = await import('./index');
		const chart = docx.chartsIn((await docx.loadDocx(fixture('chart.docx'))).model.blocks)[0];
		delete store[KEY];
		vi.resetModules();
		const fresh = await import('./chart-engine');
		const repainted = new Promise<void>((resolve) => fresh.onDocxChartPainter(resolve));
		const frame = fresh.paintDocxChart(chart, 400, 300);
		expect(frame.svg).toBeUndefined();
		expect(frame.label).toMatch(/^Chart/);
		await repainted;
		expect(fresh.paintDocxChart(chart, 400, 300).svg).toContain('<svg');
	});
});
