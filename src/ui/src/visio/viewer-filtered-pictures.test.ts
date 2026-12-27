// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { VisioDocument } from 'ooxml-core/visio';
import { demoDocument, VISIO_PICTURE_FILTER_NOTE } from 'ooxml-core/visio/ui';
import { mountViewer, type MountedViewer } from './binding';
import { loadPicturePainter } from './picture-filter';
import { drawing, FakeWorker, filtered, settle, stubFiltering } from './picture-filter.fixtures';
import { rasterFixture } from './__fixtures__/raster-fixtures.mjs';

const PLAIN = 'the blur, sharpening or noise reduction of a picture is not in it';
let viewer: MountedViewer;
/** The files saved and the SVG pages drawn. */
let blobs: Blob[];

beforeEach(async () => {
	stubFiltering();
	await loadPicturePainter();
	blobs = [];
	let count = 0;
	Object.assign(URL, {
		createObjectURL: (blob: Blob) => {
			blobs.push(blob);
			return `blob:${++count}`;
		},
	});
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
	vi.spyOn(window, 'print').mockImplementation(() => {});
});
afterEach(async () => {
	viewer.destroy();
	// A printout keeps its pictures until then.
	for (const frame of document.body.querySelectorAll('iframe'))
		frame.contentWindow!.dispatchEvent(new Event('afterprint'));
	await settle();
	document.body.replaceChildren();
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
});

function open(model: VisioDocument) {
	const host = document.createElement('div');
	document.body.append(host);
	viewer = mountViewer(host, { document: model });
	const root = viewer.element.shadowRoot!;
	return {
		root,
		run: (action: string) =>
			root.querySelector<HTMLButtonElement>(`[data-backstage-action="${action}"]`)!.click(),
		status: () => root.querySelector('[data-status]')!.textContent,
		frames: () => [...document.body.querySelectorAll('iframe')],
	};
}
/** Lets the worker answer every request that is still open. */
async function answer(result: Parameters<FakeWorker['answer']>[0] = filtered()) {
	await settle();
	FakeWorker.all.at(-1)!.answer(result);
	await vi.waitFor(() => expect(FakeWorker.all.at(-1)!.terminated).toBe(true));
	for (let i = 0; i < 5; i++) await settle();
}
const embedded = (svg: string) =>
	[...svg.matchAll(/data:image\/png;base64,([\w+/=]+)/g)].map((match) => atob(match[1]!).length);
const text = (blob: Blob) =>
	new Promise<string>((resolve) => {
		const reader = new FileReader();
		reader.onload = () => resolve(String(reader.result));
		reader.readAsText(blob);
	});
const savedSvg = () => blobs.filter((blob) => blob.type.startsWith('image/svg+xml'));

it('tells on the page when a picture turns out to stay plain', async () => {
	const { root } = open(drawing({ blur: 0.5 }));
	expect(root.textContent).not.toContain(VISIO_PICTURE_FILTER_NOTE);
	await answer(null);
	expect(root.textContent).toContain(VISIO_PICTURE_FILTER_NOTE);
});

describe('File > Export', () => {
	it('waits with an SVG for the pictures', async () => {
		const { run, status } = open(drawing({ blur: 0.5 }));
		run('export-svg');
		expect(status()).toBe('Preparing the SVG...');
		await settle();
		expect(savedSvg()).toHaveLength(0);
		await answer();
		expect(savedSvg()).toHaveLength(1);
		expect(embedded(await text(savedSvg()[0]!))).toEqual([filtered().bytes.length]);
		expect(status()).toContain('SVG export requested');
	});

	it('says that a picture in an SVG stayed plain', async () => {
		const { run, status } = open(drawing({ blur: 0.5 }));
		run('export-svg');
		await answer(null);
		expect(embedded(await text(savedSvg()[0]!))).toEqual([rasterFixture().bytes.length]);
		expect(status()).toContain(PLAIN);
	});

	it.each([true, false])('draws a PNG from the filtered pictures, worker: %s', async (works) => {
		// jsdom draws nothing: only what it is given to draw counts.
		vi.stubGlobal(
			'Image',
			class {
				onload?: () => void;
				decode = async () => {};
				set src(_: string) {
					queueMicrotask(() => this.onload?.());
				}
			},
		);
		vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
			fillRect() {},
			drawImage() {},
		} as never);
		vi.spyOn(HTMLCanvasElement.prototype, 'toBlob').mockImplementation((done) =>
			done(new Blob([], { type: 'image/png' })),
		);
		const { run, status } = open(drawing({ blur: 0.5 }));
		run('export-png');
		await answer(works ? filtered() : null);
		await vi.waitFor(() => expect(status()).not.toContain('Preparing'));
		const bytes = (works ? filtered() : rasterFixture()).bytes.length;
		expect(embedded(await text(savedSvg()[0]!))).toEqual([bytes]);
		if (works) expect(status()).toContain('PNG export requested');
		else expect(status()).toContain(PLAIN);
	});
});

describe('File > Print', () => {
	const pictures = (root: ParentNode) =>
		[...root.querySelectorAll('image')].map((node) => node.getAttribute('href'));

	it('shows the filtered pictures in the preview once they are ready', async () => {
		const { root } = open(drawing({ blur: 0.5 }));
		viewer.element.openBackstage('print');
		const preview = root.querySelector<HTMLElement & { pages: ParentNode[] }>(
			'office-ui-print-preview',
		)!;
		const set = vi.spyOn(preview, 'pages', 'set');
		await answer();
		expect(set).toHaveBeenCalledOnce();
		const [plain] = pictures(preview.pages[0]!);
		expect(plain).toBe(`blob:${blobs.length}`);
	});

	it('waits for the pictures and prints once, however often it is asked', async () => {
		const { run, status, frames } = open(drawing({ blur: 0.5 }));
		run('print');
		run('print');
		expect(status()).toBe('Preparing to print...');
		expect(frames()).toHaveLength(0);
		await answer();
		expect(frames()).toHaveLength(1);
		const last = blobs.length;
		expect(pictures(frames()[0]!.contentDocument!)).toEqual([`blob:${last}`]);
		expect(blobs[last - 1]!.size).toBe(filtered().bytes.length);
		expect(status()).not.toContain('Preparing');
	});

	it('does not print a drawing that was closed meanwhile, but the next one', async () => {
		const { run, frames } = open(drawing({ blur: 0.5 }));
		run('print');
		viewer.element.controller.setDocument(null);
		await answer();
		expect(frames()).toHaveLength(0);
		viewer.element.controller.setDocument(drawing({ blur: 0.7 }));
		run('print');
		viewer.element.controller.setDocument(structuredClone(demoDocument));
		run('print');
		expect(frames()).toHaveLength(1);
		await settle();
		expect(frames()).toHaveLength(1);
	});

	it('does not print from a viewer that went away', async () => {
		const { run, frames } = open(drawing({ blur: 0.5 }));
		run('print');
		await settle();
		viewer.destroy();
		await settle();
		await settle();
		expect(frames()).toHaveLength(0);
		expect(FakeWorker.all.at(-1)!.terminated).toBe(true);
	});
});
