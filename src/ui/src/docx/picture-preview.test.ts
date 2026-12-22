// @vitest-environment jsdom
// Live previews of a picture's look: painted on the page only, one at a time, and gone without a
// trace. The drawing itself needs a browser: `e2e/docx/picture-look.spec.ts`.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	setUpEditors,
} from './__fixtures__/picture-stories';
import type { PictureLookHost } from './picture-look';
import { createPicturePreview } from './picture-preview';

const bake = vi.hoisted(() => ({
	openPicture: vi.fn(),
	openPicturePreview: vi.fn(),
	bakePicture: vi.fn(),
}));
vi.mock('../picture-look-bake', () => bake);

setUpEditors();
const IMAGE = 'word/media/image1.png';
const closed = vi.fn();
let hover = true;
let urls: string[] = [];

beforeEach(() => {
	vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
	hover = true;
	urls = [];
	closed.mockReset();
	bake.openPicturePreview.mockReset().mockImplementation(async () => ({
		bitmap: { width: 240, height: 120, close: closed },
		source: new Blob([]),
		fullWidth: 4000,
	}));
	bake.bakePicture
		.mockReset()
		.mockImplementation(async () => ({ image: new Blob([], { type: 'image/png' }) }));
	// Not `stubGlobal`: undoing it would undo the stubs of `setUpEditors` too.
	Object.defineProperty(globalThis, 'matchMedia', {
		configurable: true,
		value: () => ({ matches: hover, addEventListener() {}, removeEventListener() {} }),
	});
	let next = 0;
	vi.spyOn(URL, 'createObjectURL').mockImplementation(() => {
		const url = `blob:preview-${next++}`;
		urls.push(url);
		return url;
	});
	vi.spyOn(URL, 'revokeObjectURL').mockImplementation((url) => {
		urls = urls.filter((item) => item !== url);
	});
	Object.defineProperty(HTMLImageElement.prototype, 'decode', {
		configurable: true,
		value: async () => undefined,
	});
});
afterEach(() => {
	Reflect.deleteProperty(HTMLImageElement.prototype, 'decode');
	vi.useRealTimers();
	Reflect.deleteProperty(globalThis, 'matchMedia');
	vi.restoreAllMocks();
});

async function setUp(extra: Partial<PictureLookHost> = {}) {
	// Real timers while the file loads.
	vi.useRealTimers();
	const opened = await openPackage(
		await packageOf({
			body: paragraph(pictureRun({ id: 1 })),
			bodyRels: imageRel('rId1', 'media/image1.png'),
			parts: { [IMAGE]: noisePng(240, 120) },
		}),
	);
	opened.select(0);
	vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
	const inserts = opened.core.inserts as unknown as { pictureLookHost(): PictureLookHost };
	const host = { ...inserts.pictureLookHost(), ...extra };
	const image = () => opened.view.dom.querySelector<HTMLImageElement>('img[data-docx-image]')!;
	return {
		...opened,
		preview: createPicturePreview(host),
		src: () => image().getAttribute('src'),
		drawings: () => image().parentElement!.querySelectorAll('svg').length,
	};
}
const rest = async () => {
	await vi.advanceTimersByTimeAsync(100);
	for (let turn = 0; turn < 20; turn++) await Promise.resolve();
};

describe('live preview of a picture', () => {
	it('paints a format on the page and takes it away, with no transaction', async () => {
		const { preview, view, drawings } = await setUp();
		const { state } = view;
		const before = drawings();
		preview.show({ edits: [{ key: 'color', value: 'grayscale' }] });
		expect(drawings()).toBe(before);
		await rest();
		expect(drawings()).toBe(before + 1);
		preview.end();
		expect(drawings()).toBe(before);
		expect(view.state).toBe(state);
		expect(bake.openPicturePreview).not.toHaveBeenCalled();
	});

	it('draws a look on one small copy, stages nothing and frees what it made', async () => {
		const { preview, view, core, src } = await setUp();
		const { state } = view;
		const before = src();
		const held = urls.length;
		preview.show({ settings: { sharpen: 0.5 } });
		await rest();
		expect(src()).toMatch(/^blob:preview-/);
		expect(src()).not.toBe(before);
		preview.show({ settings: { saturation: 0 } });
		await rest();
		expect(bake.openPicturePreview).toHaveBeenCalledTimes(1);
		expect(bake.bakePicture.mock.lastCall?.[4]).toBe(4000);
		expect(urls).toHaveLength(held + 1);
		preview.end();
		await rest();
		expect(src()).toBe(before);
		expect(urls).toHaveLength(held);
		expect(closed).toHaveBeenCalledTimes(1);
		expect(view.state).toBe(state);
		expect(core.inserts.pendingMedia.size).toBe(0);
	});

	it('is taken away before the document is printed', async () => {
		const { preview, drawings } = await setUp();
		const before = drawings();
		preview.show({ edits: [{ key: 'color', value: 'grayscale' }] });
		await rest();
		expect(drawings()).toBe(before + 1);
		window.dispatchEvent(new Event('beforeprint'));
		expect(drawings()).toBe(before);
	});

	it('leaves nothing behind when the page cannot be painted', async () => {
		const { preview, drawings } = await setUp({
			printedPages: () => {
				throw new Error('no page');
			},
		});
		const before = drawings();
		preview.show({ edits: [{ key: 'color', value: 'grayscale' }] });
		await rest();
		expect(drawings()).toBe(before);
	});

	it('draws only the last of the entries passed over', async () => {
		const { preview } = await setUp();
		for (const sharpen of [0.1, 0.2, 0.3]) preview.show({ settings: { sharpen } });
		await rest();
		expect(bake.bakePicture).toHaveBeenCalledTimes(1);
		expect(bake.bakePicture.mock.lastCall?.[2]).toEqual({ sharpen: 0.3 });
	});

	it('drops a drawing that finishes after the pointer left', async () => {
		const { preview, src } = await setUp();
		const before = src();
		const held = urls.length;
		let finish: (value: unknown) => void = () => undefined;
		bake.bakePicture.mockImplementation(() => new Promise((resolve) => (finish = resolve)));
		preview.show({ settings: { sharpen: 0.5 } });
		await rest();
		preview.end();
		finish({ image: new Blob([], { type: 'image/png' }) });
		await rest();
		expect(src()).toBe(before);
		expect(urls).toHaveLength(held);
	});

	it('shows nothing without a hovering pointer, when turned off, or in a read-only view', async () => {
		let on = true;
		const { preview, view, drawings } = await setUp({ livePreview: () => on });
		const before = drawings();
		const tried = async () => {
			preview.show({ edits: [{ key: 'color', value: 'grayscale' }] });
			await rest();
			const shown = drawings();
			preview.end();
			return shown;
		};
		hover = false;
		expect(await tried()).toBe(before);
		hover = true;
		on = false;
		expect(await tried()).toBe(before);
		on = true;
		expect(await tried()).toBe(before + 1);
		view.setProps({ editable: () => false });
		expect(await tried()).toBe(before);
	});

	it('keeps the picture when a look cannot be drawn', async () => {
		const { preview, src } = await setUp();
		const before = src();
		bake.bakePicture.mockRejectedValue(new Error('no canvas'));
		preview.show({ settings: { sharpen: 0.5 } });
		await rest();
		expect(src()).toBe(before);
	});
});
