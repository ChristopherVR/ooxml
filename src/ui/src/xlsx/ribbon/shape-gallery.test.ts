// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

// The Shapes gallery draws its thumbnails with the preset geometry, which loads on demand. The
// test setup has registered it; each test starts from a fresh, unloaded registry and module graph
// and puts the suite's back afterwards.
const KEY = Symbol.for('ooxml-core.xlsx.geometryEngine.v1');
const store = globalThis as typeof globalThis & Record<symbol, unknown>;
let saved: unknown;

beforeEach(() => {
	saved = store[KEY];
	delete store[KEY];
	vi.resetModules();
});
afterEach(() => {
	document.body.innerHTML = '';
	delete store[KEY];
	if (saved) Object.defineProperty(store, KEY, { value: saved, configurable: true });
	vi.resetModules();
});

async function shapesGallery() {
	const { insertShapeCommands, shapeGallery } = await import('../commands/insert-shapes');
	const { createTestContext } = await import('../commands/test-support');
	const { renderSharedGallery } = await import('./shared-gallery');
	const xlsx = await import('ooxml-core/xlsx');
	const ctx = createTestContext(xlsx.createWorkbook());
	ctx.commands.registerAll(insertShapeCommands());
	const command = ctx.commands.get('insert.shapes')!;
	const control = shapeGallery();
	if (control.kind !== 'gallery') throw new Error('not a gallery');
	const updates: (() => void)[] = [];
	const gallery = renderSharedGallery(
		{ ctx, doc: document, updates, isHidden: () => false },
		control,
		command,
	);
	ctx.root.append(gallery);
	for (const update of updates) update();
	const open = () => {
		gallery.querySelector<HTMLButtonElement>('[data-gallery="insert.shapes"]')!.click();
		return gallery.querySelectorAll('.popup .tile');
	};
	return { xlsx, ctx, gallery, open };
}

it('offers the shapes by name before the geometry has loaded, and loads it on approach', async () => {
	const { xlsx, gallery, open } = await shapesGallery();
	const tiles = open();
	expect(tiles.length).toBeGreaterThan(20);
	expect(gallery.querySelectorAll('.popup .tile svg')).toHaveLength(0);
	expect(xlsx.currentXlsxGeometryKit()).toBeUndefined();
	gallery.dispatchEvent(new Event('pointerenter'));
	await vi.waitFor(() =>
		expect(gallery.querySelectorAll('.popup .tile svg path[d^="M"]').length).toBe(tiles.length),
	);
	expect(xlsx.currentXlsxGeometryKit()).toBeDefined();
});

it('inserts a shape only once the geometry has loaded', async () => {
	const { xlsx, ctx } = await shapesGallery();
	await ctx.commands.run('insert.shapes', 'star5');
	const drawing = ctx.workbook()!.sheets[0]!.drawings[0];
	expect(drawing?.kind === 'unsupported' && drawing.shape?.geometry).toBe('star5');
	expect(xlsx.currentXlsxGeometryKit()).toBeDefined();
});
