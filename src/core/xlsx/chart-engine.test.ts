import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

// The engine's registry is shared on globalThis by every copy of `chart-engine-state.ts`, and the
// test setup has registered the kit; each test starts from a fresh, unloaded registry and module
// graph, and puts the suite's back afterwards.
const KEY = Symbol.for('ooxml-core.xlsx.chartEngine.v1');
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

describe('the Excel chart engine loads only for a workbook with a chart', () => {
	it('a blank workbook is edited, saved and loaded again without it', async () => {
		const xlsx = await import('./index');
		const workbook = xlsx.createWorkbook();
		const session = xlsx.createEditSession(workbook);
		session.setCellValue(0, 0, 0, 'Sales');
		session.setCellValue(0, 1, 0, 42);
		session.insertRows(0, 0, 1);
		session.addSheet();
		const loaded = await xlsx.loadXlsx(await xlsx.saveXlsx(workbook));
		xlsx.createEditSession(loaded).duplicateSheet(0);
		await xlsx.saveXlsx(loaded);
		expect(xlsx.xlsxChartEngineReady()).toBe(false);
	});

	it('a workbook with a chart loads it before its sheets are read', async () => {
		const xlsx = await import('./index');
		const loaded = await xlsx.loadXlsx(fixture('excel-chart-families.xlsx'));
		expect(xlsx.xlsxChartEngineReady()).toBe(true);
		expect(xlsx.workbookHasCharts(loaded)).toBe(true);
		const charts = loaded.sheets.flatMap((sheet) =>
			sheet.drawings.filter((drawing) => drawing.kind === 'chart'),
		);
		expect(charts.length).toBeGreaterThan(0);
		expect(charts.every((chart) => chart.chartSpace)).toBe(true);
		const again = await xlsx.loadXlsx(await xlsx.saveXlsx(loaded));
		expect(again.sheets.flatMap((sheet) => sheet.drawings).length).toBe(
			loaded.sheets.flatMap((sheet) => sheet.drawings).length,
		);
	});

	it('saving a workbook that gained a chart loads the writer first', async () => {
		const xlsx = await import('./index');
		const charted = await xlsx.loadXlsx(fixture('excel-chart-families.xlsx'));
		const chart = charted.sheets
			.flatMap((sheet) => sheet.drawings)
			.find((drawing) => drawing.kind === 'chart');
		// A chart arrives in a blank workbook another way (a collaborator's insert): the model
		// holds it, and the engine is not loaded in this fresh registry.
		delete store[KEY];
		vi.resetModules();
		const fresh = await import('./index');
		const workbook = fresh.createWorkbook();
		workbook.sheets[0]!.drawings.push(structuredClone(chart!));
		expect(fresh.xlsxChartEngineReady()).toBe(false);
		const saved = await fresh.loadXlsx(await fresh.saveXlsx(workbook));
		expect(fresh.xlsxChartEngineReady()).toBe(true);
		expect(saved.sheets[0]!.drawings.some((drawing) => drawing.kind === 'chart')).toBe(true);
	});

	it('tells a view waiting for it when it has loaded', async () => {
		const xlsx = await import('./index');
		expect(xlsx.loadedXlsxChartKit()).toBeUndefined();
		const ready = new Promise<void>((resolve) => xlsx.onXlsxChartEngine(resolve));
		await ready;
		expect(xlsx.loadedXlsxChartKit()?.writeChart).toBeTypeOf('function');
	});

	it('inserting a chart waits for it', async () => {
		const xlsx = await import('./index');
		const workbook = xlsx.createWorkbook();
		const session = xlsx.createEditSession(workbook);
		const chart = { anchor: { from: { row: 0, col: 2, rowOffset: 0, colOffset: 0 } } };
		const add = () =>
			session.addChart(0, {
				...chart,
				chartType: 'column',
				series: [],
				showLegend: true,
			});
		expect(add).toThrow(/chart engine has not loaded/);
		await xlsx.loadXlsxChartEngine();
		expect(add()).toBe(0);
		expect(xlsx.workbookHasCharts(workbook)).toBe(true);
	});
});
