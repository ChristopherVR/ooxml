// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument } from 'ooxml-core/docx';

const loading = vi.hoisted(() => ({
	current: undefined as Promise<boolean> | undefined,
	preload: undefined as unknown,
}));
vi.mock('./picture-frame', async (original) => ({
	...(await original<typeof import('./picture-frame')>()),
	pictures3dLoading: () => loading.current,
	preloadPictures3d: (content: unknown) => (loading.preload = content),
}));

import { createPrintLayoutController } from './print-layout-view';

afterEach(() => {
	loading.current = undefined;
	vi.restoreAllMocks();
});

function setup() {
	const onLayout = vi.fn();
	const controller = createPrintLayoutController(
		document.createElement('div'),
		() => {},
		undefined,
		onLayout,
	);
	const print = vi.spyOn(window, 'print').mockImplementation(() => {});
	let settle!: (loaded: boolean) => void;
	loading.current = new Promise((resolve) => (settle = resolve));
	return { controller, print, onLayout, settle };
}

describe('pages with 3-D pictures whose drawing code is loading', () => {
	it.each([true, false])('print once it has settled (loaded: %s)', async (loaded) => {
		const { controller, print, settle } = setup();
		controller.print(createDocument(), () => {});
		controller.print(createDocument(), () => {});
		expect(print).not.toHaveBeenCalled();
		settle(loaded);
		await vi.waitFor(() => expect(print).toHaveBeenCalledTimes(1));
		controller.disconnect();
	});

	it('are not printed after another document was opened', async () => {
		const { controller, print, settle } = setup();
		controller.print(createDocument(), () => {});
		controller.reset();
		settle(true);
		await loading.current;
		await Promise.resolve();
		expect(print).not.toHaveBeenCalled();
		controller.disconnect();
	});

	it('are copied again for the thumbnails once it is there, and not after a failure', async () => {
		for (const loaded of [true, false]) {
			const { controller, onLayout, settle } = setup();
			controller.setActive(true);
			controller.relayoutNow(createDocument());
			const version = controller.layoutVersion();
			onLayout.mockClear();
			controller.pageSnapshot(0);
			controller.pageSnapshot(0);
			settle(loaded);
			await loading.current;
			await Promise.resolve();
			expect(onLayout).toHaveBeenCalledTimes(loaded ? 1 : 0);
			expect(controller.layoutVersion()).toBe(loaded ? version + 1 : version);
			controller.disconnect();
		}
	});

	it('have it asked for as the document opens, for headers, footers and notes', () => {
		const { controller } = setup();
		const model = createDocument();
		controller.relayoutNow(model);
		expect(loading.preload).toEqual([model.sections, model.footnotes, model.endnotes]);
		controller.disconnect();
	});
});
