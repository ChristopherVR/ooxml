// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { VisioDocument, VisioImage } from 'ooxml-core/visio';
import { demoDocument, VISIO_PICTURE_FILTER_NOTE as FILTER_NOTE } from 'ooxml-core/visio/ui';
import { exportPageSvg } from './export-svg';
import { loadPicturePainter } from './picture-filter';
import { filterHold } from './picture-filter-store';
import type { PictureFilterRequest, PictureFilterResponse } from './picture-filter-worker';
import { createPrintSnapshot } from './print-snapshot';
import { markValidatedDocument, renderValidatedPage, type RenderResult } from './render-svg';
import { masterPreview } from './shapes-document';
import { rasterFixture } from './__fixtures__/raster-fixtures.mjs';

/** Records what the page asks for; a test answers. */
class FakeWorker {
	static all: FakeWorker[] = [];
	onmessage?: (event: { data: PictureFilterResponse }) => void;
	onerror?: (event: Event) => void;
	sent: PictureFilterRequest[] = [];
	terminated = false;
	constructor() {
		FakeWorker.all.push(this);
	}
	postMessage(request: PictureFilterRequest) {
		this.sent.push(request);
	}
	terminate() {
		this.terminated = true;
	}
	answer(data: PictureFilterResponse = filtered()) {
		this.onmessage!({ data });
	}
}
/** What the worker makes of the picture: other bytes of an equally valid file. */
const filtered = (size = 200) =>
	rasterFixture('image/png', size) as NonNullable<PictureFilterResponse>;
const requests = () => FakeWorker.all.flatMap((worker) => worker.sent);
const settle = () => new Promise((resolve) => setTimeout(resolve));

function drawing(...pictures: Partial<VisioImage>[]): VisioDocument {
	const model = structuredClone(demoDocument) as VisioDocument;
	const page = model.pages[0]!;
	const [shape] = page.shapes;
	page.shapes = pictures.map((over, index) => ({
		...shape!,
		children: [],
		id: String(index + 1),
		image: { ...rasterFixture(), x: 0, y: 0, width: 1, height: 1, ...over } as VisioImage,
	}));
	page.connectors = [];
	model.pages = [page];
	return model;
}
/** The drawing as an edit leaves it: read again, into new arrays. */
const reread = (model: VisioDocument): VisioDocument => ({
	...model,
	pages: model.pages.map((page) => ({
		...page,
		shapes: page.shapes.map((shape) => ({
			...shape,
			image: { ...shape.image!, bytes: Uint8Array.from(shape.image!.bytes) },
		})),
	})),
});
const live: RenderResult[] = [];
function show(model: VisioDocument, onWarning?: (message: string) => void) {
	markValidatedDocument(model);
	const result = renderValidatedPage(model, model.pages[0]!, onWarning ? { onWarning } : {});
	live.push(result);
	return result;
}
const hrefs = (root: ParentNode) =>
	[...root.querySelectorAll('image')].map((node) => node.getAttribute('href'));

const created: string[] = [];
const revoked: string[] = [];
beforeEach(async () => {
	created.length = revoked.length = 0;
	FakeWorker.all = [];
	vi.stubGlobal('Worker', FakeWorker);
	vi.stubGlobal('OffscreenCanvas', class {});
	vi.stubGlobal(
		'URL',
		Object.assign(class extends URL {}, {
			createObjectURL: () => {
				created.push(`blob:${created.length + 1}`);
				return created.at(-1)!;
			},
			revokeObjectURL: (url: string) => revoked.push(url),
		}),
	);
	await loadPicturePainter();
});
afterEach(async () => {
	for (const result of live.splice(0)) result.dispose();
	await settle();
	vi.unstubAllGlobals();
});

describe('a picture with a blur, sharpening or noise reduction', () => {
	it('shows the plain picture until the filtered one is ready', async () => {
		const warnings: string[] = [];
		const page = show(drawing({ blur: 0.5 }), (message) => warnings.push(message));
		expect(hrefs(page.svg)).toEqual(['blob:1']);
		// A copy of the shape, as a drag shows one.
		const copy = page.svg.querySelector('image')!.parentElement!;
		await settle();
		copy.after(copy.cloneNode(true));
		expect(requests()).toMatchObject([{ filter: { blur: 0.5, sharpen: 0, denoise: 0 } }]);
		FakeWorker.all[0]!.answer();
		await page.ready;
		expect(hrefs(page.svg)).toEqual(['blob:2', 'blob:2']);
		expect(warnings).toEqual([]);
		expect(FakeWorker.all[0]!.terminated).toBe(true);
	});

	it('works out one picture with the same cells once', async () => {
		const page = show(drawing({ blur: 0.5 }, { blur: 0.5 }, { sharpen: 1 }));
		await settle();
		FakeWorker.all[0]!.answer();
		FakeWorker.all[0]!.answer(filtered(300));
		await page.ready;
		expect(requests().map(({ filter }) => filter.blur)).toEqual([0.5, 0]);
		const [first, second, third] = hrefs(page.svg);
		expect(first).toBe(second);
		expect(third).not.toBe(first);
	});

	it('keeps it when the page is drawn anew after an edit, which reads new bytes', async () => {
		const model = drawing({ blur: 0.5 });
		const before = show(model);
		await settle();
		FakeWorker.all[0]!.answer();
		await before.ready;
		before.dispose();
		const after = show(reread(model));
		expect(after.ready).toBeUndefined();
		expect(hrefs(after.svg)).toEqual(['blob:3']);
		await settle();
		expect(requests()).toHaveLength(1);
	});

	it('goes on with work the redrawn page still needs', async () => {
		const model = drawing({ blur: 0.5 });
		const before = show(model);
		await settle();
		before.dispose();
		const after = show(reread(model));
		await settle();
		expect(requests()).toHaveLength(1);
		FakeWorker.all[0]!.answer();
		await after.ready;
		expect(hrefs(after.svg)).toEqual([created.at(-1)]);
	});

	it('stops the work and frees every URL when the page goes away', async () => {
		const page = show(drawing({ blur: 0.5 }, { sharpen: 1 }));
		await settle();
		page.dispose();
		await settle();
		expect(FakeWorker.all[0]!.terminated).toBe(true);
		expect(requests()).toHaveLength(1);
		const done = show(drawing({ blur: 0.5 }));
		await settle();
		FakeWorker.all.at(-1)!.answer();
		await done.ready;
		done.dispose();
		expect([...revoked].sort()).toEqual([...created].sort());
	});

	it('keeps the plain picture and says so when the work fails', async () => {
		const warnings: string[] = [];
		const note = (message: string) => warnings.push(message);
		const page = show(drawing({ blur: 0.5 }, { sharpen: 1 }), note);
		await settle();
		FakeWorker.all[0]!.answer(null);
		FakeWorker.all[0]!.onerror!(new Event('error'));
		await page.ready;
		expect(warnings).toEqual([FILTER_NOTE]);
		expect(hrefs(page.svg)).toEqual(['blob:1', 'blob:2']);
	});

	it('stops at the pixels of a page before anything is decoded', async () => {
		const warnings: string[] = [];
		const large = { blur: 0.5, pixelWidth: 4000, pixelHeight: 4000 };
		const more = [large, { ...large, blur: 0.6 }, { ...large, blur: 0.7 }];
		const page = show(drawing(...more), (message) => warnings.push(message));
		await settle();
		expect(warnings).toEqual([FILTER_NOTE]);
		FakeWorker.all[0]!.answer();
		FakeWorker.all[0]!.answer();
		await page.ready;
		expect(requests().map(({ filter }) => filter.blur)).toEqual([0.5, 0.6]);
	});

	it.each([
		['an SVG picture', { mimeType: 'image/svg+xml' as const }],
		['a browser without workers', {}],
	])('is plain with a notice for %s', async (name, over) => {
		if (name.includes('browser')) vi.stubGlobal('Worker', undefined);
		const warnings: string[] = [];
		await show(drawing({ blur: 0.5, ...over }), (message) => warnings.push(message)).ready;
		expect(warnings).toEqual([FILTER_NOTE]);
		expect(requests()).toEqual([]);
	});

	it('does nothing for a drawing without these cells or for an icon', async () => {
		expect(show(drawing({ brightness: 0.75 })).ready).toBeUndefined();
		const { shapes, ...page } = drawing({ blur: 1 }).pages[0]!;
		const icon = masterPreview({ ...page, id: '2', shapes } as never);
		expect(icon!.querySelector('image')).not.toBeNull();
		await settle();
		expect(FakeWorker.all).toEqual([]);
	});
});

describe('the filtered pictures in output', () => {
	const embedded = (svg: string) =>
		[...svg.matchAll(/data:image\/png;base64,([\w+/=]+)/g)].map((match) => atob(match[1]!).length);

	it('are in the SVG once they show, and named in its notice until then', async () => {
		const model = drawing({ blur: 0.5 });
		const before = exportPageSvg(model);
		expect(before.diagnostics.map((note) => note.message)).toContain(FILTER_NOTE);
		expect(before.svg).toContain('data-picture-filter="0.5 0 0 1 1"');
		const page = show(model);
		await settle();
		FakeWorker.all[0]!.answer();
		await page.ready;
		const after = exportPageSvg(reread(model));
		expect(after.svg).not.toContain('data-picture-filter');
		expect(after.diagnostics.map((note) => note.message)).not.toContain(FILTER_NOTE);
		expect(embedded(after.svg)).toEqual([filtered().bytes.length]);
		expect(exportPageSvg(model).svg).toBe(after.svg);
		// Output that can wait puts them in itself.
		expect(exportPageSvg(model, 0, { paintedBytes: 0 }).svg).toContain('data-picture-filter');
	});

	it('leave the plain picture where the file has no room for them', async () => {
		const model = drawing({ blur: 0.5 }, { sharpen: 1 });
		const page = show(model);
		await settle();
		FakeWorker.all[0]!.answer(filtered(300_000));
		FakeWorker.all[0]!.answer(filtered(2000));
		await page.ready;
		const result = exportPageSvg(model, 0, { maxBytes: 100_000 });
		expect(result.byteLength).toBeLessThan(100_000);
		expect(embedded(result.svg).sort((a, b) => a - b)).toEqual([
			rasterFixture().bytes.length,
			filtered(2000).bytes.length,
		]);
		expect(result.diagnostics.map((note) => note.message)).toContain(FILTER_NOTE);
	});

	it('never push a print snapshot past its limit', async () => {
		const model = drawing({ blur: 0.5 });
		model.pages.push({ ...reread(model).pages[0]!, id: 'second' });
		const page = show(model);
		await settle();
		FakeWorker.all[0]!.answer(filtered(60_000));
		await page.ready;
		const snapshot = createPrintSnapshot(model, {
			pageIndices: [0, 1],
			limits: { maxTotalBytes: 150_000 },
		});
		// There is room for one of them, whichever page has it left.
		expect(snapshot.pages.filter((item) => embedded(item.svg)[0]! > 50_000)).toHaveLength(1);
		expect(snapshot.byteLength).toBeLessThan(150_000);
	});

	it('are worked out for output that can wait, with the colours still to be applied', async () => {
		const { bakePictureFilters, dropFiltered } = await loadPicturePainter();
		const model = drawing({ blur: 0.5, brightness: 0.75 }, { blur: 0.5 }, {});
		const svg = new DOMParser().parseFromString(
			exportPageSvg(model).svg,
			'image/svg+xml',
		).documentElement;
		const hold = filterHold();
		const baking = bakePictureFilters(svg, hold);
		expect(requests()).toHaveLength(1);
		expect(requests()[0]!.bytes).toEqual(rasterFixture().bytes);
		FakeWorker.all[0]!.answer();
		expect(await baking).toBe(true);
		dropFiltered(hold);
		const uses = [...svg.querySelectorAll('use')];
		const source = (use: Element) =>
			embedded(
				svg.querySelector(use.getAttributeNS('http://www.w3.org/1999/xlink', 'href')!)!.outerHTML,
			)[0];
		expect(uses.map(source)).toEqual([
			filtered().bytes.length,
			filtered().bytes.length,
			rasterFixture().bytes.length,
		]);
		expect(uses[0]!.getAttribute('filter')).toMatch(/visio-image-adjust/);
	});
});
