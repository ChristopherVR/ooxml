import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

// The engines' registries are shared on globalThis by every copy of `engine-state.ts`, and the
// test setup has registered the kits; each test starts from fresh, unloaded registries and module
// graph, and puts the suite's back afterwards.
const KEYS = ['xlsx.geometryEngine.v1', 'xlsx.smartArtEngine.v1'].map((name) =>
	Symbol.for(`ooxml-core.${name}`),
);
const store = globalThis as typeof globalThis & Record<symbol, unknown>;
const saved = new Map<symbol, unknown>();

beforeEach(() => {
	for (const key of KEYS) {
		saved.set(key, store[key]);
		delete store[key];
	}
	vi.resetModules();
});
afterEach(() => {
	for (const key of KEYS) {
		delete store[key];
		const value = saved.get(key);
		if (value) Object.defineProperty(store, key, { value, configurable: true });
	}
	saved.clear();
	vi.resetModules();
});

const fixture = (name: string) =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__', name)));

const anchor = { from: { row: 1, col: 1, rowOffset: 0, colOffset: 0 } };

describe('the Excel shape geometry loads only for a workbook that draws with it', () => {
	it('a blank workbook is edited, saved and loaded again without it', async () => {
		const xlsx = await import('./index');
		const workbook = xlsx.createWorkbook();
		xlsx.createEditSession(workbook).setCellValue(0, 0, 0, 'Plain');
		await xlsx.loadXlsx(await xlsx.saveXlsx(workbook));
		expect(xlsx.currentXlsxGeometryKit()).toBeUndefined();
	});

	it('a workbook with shapes loads it before it is returned', async () => {
		const xlsx = await import('./index');
		const { workbookNeedsGeometry } = await import('./geometry-engine');
		const loaded = await xlsx.loadXlsx(fixture('excel-shapes.xlsx'));
		expect(workbookNeedsGeometry(loaded)).toBe(true);
		expect(xlsx.currentXlsxGeometryKit()?.evaluatePresetShape).toBeTypeOf('function');
	});

	it('inserts and saves a shape without it, which a view draws once it has loaded', async () => {
		const xlsx = await import('./index');
		const workbook = xlsx.createWorkbook();
		const session = xlsx.createEditSession(workbook);
		const index = session.addShape(0, anchor, { kind: 'preset', preset: 'star5', name: 'Star' });
		expect(() =>
			session.addShape(0, anchor, { kind: 'preset', preset: 'notAShape', name: 'x' }),
		).toThrow(RangeError);
		expect(xlsx.currentXlsxGeometryKit()).toBeUndefined();
		const again = await xlsx.loadXlsx(await xlsx.saveXlsx(workbook));
		const shape = again.sheets[0]!.drawings[index];
		expect(shape?.kind === 'unsupported' && shape.shape?.geometry).toBe('star5');
		// Loading the saved workbook drew with the geometry, so it has loaded now.
		expect(xlsx.currentXlsxGeometryKit()).toBeDefined();
	});

	it('tells a view waiting for it when it has loaded', async () => {
		const xlsx = await import('./index');
		const ready = new Promise<void>((resolve) => xlsx.onXlsxGeometryEngine(resolve));
		expect(xlsx.loadedXlsxGeometryKit()).toBeUndefined();
		await ready;
		expect(xlsx.loadedXlsxGeometryKit()?.lookupPresetShape('star5')).toBeDefined();
	});
});

describe('the Excel SmartArt engine loads only to edit or write a diagram', () => {
	it('a workbook with SmartArt is read and saved verbatim without it', async () => {
		const xlsx = await import('./index');
		const loaded = await xlsx.loadXlsx(fixture('excel-smartart.xlsx'));
		const diagrams = loaded.sheets.flatMap((sheet) =>
			sheet.drawings.filter((drawing) => drawing.kind === 'smartArt'),
		);
		expect(diagrams.length).toBeGreaterThan(0);
		expect(diagrams.some((diagram) => diagram.nodes.length > 0)).toBe(true);
		const again = await xlsx.loadXlsx(await xlsx.saveXlsx(loaded));
		expect(
			again.sheets.flatMap((sheet) => sheet.drawings).filter((d) => d.kind === 'smartArt').length,
		).toBe(diagrams.length);
		await expect(
			import('./engine-state').then(({ smartArtEngineState }) => smartArtEngineState.kit),
		).resolves.toBeUndefined();
	});

	it('editing a diagram needs it, and saving the edit loads its writer', async () => {
		const xlsx = await import('./index');
		const loaded = await xlsx.loadXlsx(fixture('excel-smartart.xlsx'));
		const sheet = loaded.sheets.findIndex((s) => s.drawings.some((d) => d.kind === 'smartArt'));
		const index = loaded.sheets[sheet]!.drawings.findIndex((d) => d.kind === 'smartArt');
		const diagram = loaded.sheets[sheet]!.drawings[index];
		const node = diagram?.kind === 'smartArt' ? diagram.nodes[0] : undefined;
		expect(node).toBeDefined();
		const session = xlsx.createEditSession(loaded);
		const edit = () =>
			session.editSmartArt(sheet, index, { kind: 'text', nodeId: node!.id, text: 'Edited' });
		expect(edit).toThrow(/SmartArt engine has not loaded/);
		await xlsx.loadXlsxSmartArtEngine();
		expect(edit().changed).toBe(true);
		const again = await xlsx.loadXlsx(await xlsx.saveXlsx(loaded));
		const reread = again.sheets[sheet]!.drawings[index];
		expect(reread?.kind === 'smartArt' && reread.nodes.some((n) => n.text === 'Edited')).toBe(true);
	});
});
