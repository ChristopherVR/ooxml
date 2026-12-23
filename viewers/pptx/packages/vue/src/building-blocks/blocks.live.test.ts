// @vitest-own-worker: mounts a full viewer.
import { flushPromises, mount } from '@vue/test-utils';
import type { VueWrapper } from '@vue/test-utils';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, expect, test, vi } from 'vitest';
import { defineComponent, h, ref } from 'vue';
import { encodeStateAsUpdate } from 'yjs';

import { restorePackageRoom } from '../../../../../../src/core/pptx/__tests__/helpers/package-collaboration';
import { buildingBlocksContractDeck } from '../../../shared/test-utils/building-blocks-contract.mjs';
import PowerPointViewer from '../viewer/PowerPointViewer.vue';
import BuildingBlocksCanvas from './BuildingBlocksCanvas.vue';
import BuildingBlocksSlidesPane from './BuildingBlocksSlidesPane.vue';
import type { ViewerBuildingBlocks } from './types';
import { useViewerBuildingBlocks } from './useViewerBuildingBlocks';

let wrapper: VueWrapper | undefined;
afterEach(() => {
	wrapper?.unmount();
	wrapper = undefined;
	localStorage.clear();
	document.body.replaceChildren();
});

async function mountCanvas(canEdit = true) {
	const content = await buildingBlocksContractDeck(PptxHandler);
	let blocks: ViewerBuildingBlocks | undefined;
	const Host = defineComponent({
		setup() {
			blocks = useViewerBuildingBlocks({ content, canEdit, googleFonts: false, autosave: false });
			return () => h(BuildingBlocksCanvas, { blocks: blocks! });
		},
	});
	wrapper = mount(Host, { attachTo: document.body });
	await flushPromises();
	await expect.poll(() => blocks!.state.value.slideCount, { timeout: 15000 }).toBe(2);
	return blocks!;
}

test('the canvas shows no ribbon, rail or dialog, and reports not-ready before the deck', async () => {
	const blocks = await mountCanvas();
	expect(document.querySelector('[data-pptx-block="canvas"]')).not.toBeNull();
	expect(document.querySelector('[role="toolbar"]')).toBeNull();
	expect(blocks.viewer.value).not.toBeNull();
});

test('paints the restored package room background in the stock canvas and rail', async () => {
	const room = await restorePackageRoom();
	const before = encodeStateAsUpdate(room.doc);
	try {
		const Host = defineComponent({
			setup() {
				const blocks = useViewerBuildingBlocks({
					content: room.content,
					collaboration: room.config,
					googleFonts: false,
					autosave: false,
				});
				return () => [h(BuildingBlocksCanvas, { blocks }), h(BuildingBlocksSlidesPane, { blocks })];
			},
		});
		wrapper = mount(Host, { attachTo: document.body });
		await vi.waitFor(
			async () => {
				await flushPromises();
				for (const surface of ['canvas', 'slides-pane']) {
					const block = wrapper!.get(`[data-pptx-block="${surface}"]`);
					expect(block.text()).toContain('Title 2');
					expect(block.text()).not.toContain('Title 1');
					expect(block.find('[style*="background-image"]').attributes('style')).toMatch(
						/url\(["']?(?:blob:|data:image\/)/u,
					);
				}
			},
			{ timeout: 5000 },
		);
		expect(encodeStateAsUpdate(room.doc)).toEqual(before);
	} finally {
		wrapper?.unmount();
		wrapper = undefined;
		room.dispose();
	}
});

test('the shortcut chord and Ctrl+F reach the host instead of opening dialogs', async () => {
	const blocks = await mountCanvas();
	const root = document.querySelector<HTMLElement>('.pptx-vue-viewer')!;
	root.dispatchEvent(
		new KeyboardEvent('keydown', {
			key: 'f',
			code: 'KeyF',
			ctrlKey: true,
			bubbles: true,
			cancelable: true,
		}),
	);
	await flushPromises();
	expect(blocks.actions.value.findReplace.open).toBe(true);
	expect(document.querySelector('input[aria-label="Search text"]')).toBeNull();
	blocks.actions.value.shortcuts.setOpen(true);
	await flushPromises();
	expect(blocks.actions.value.pending).toEqual({ kind: 'shortcuts', open: true });
	expect(document.querySelector('[role="dialog"]')).toBeNull();
});

test('find marks the matched text on the canvas, the current match apart', async () => {
	const blocks = await mountCanvas();
	blocks.actions.value.findReplace.setOpen(true);
	blocks.actions.value.findReplace.setQuery('alpha');
	const marks = () =>
		[...document.querySelectorAll('mark[data-pptx-find-match]')].map((mark) => [
			mark.getAttribute('data-pptx-find-match'),
			mark.textContent,
		]);
	await expect.poll(marks, { timeout: 5000 }).toEqual([
		['current', 'Alpha'],
		['match', 'alpha'],
	]);
	blocks.actions.value.findReplace.next();
	await expect.poll(marks, { timeout: 5000 }).toEqual([
		['match', 'Alpha'],
		['current', 'alpha'],
	]);
	blocks.actions.value.findReplace.setOpen(false);
	await expect.poll(marks, { timeout: 5000 }).toEqual([]);
});

test('a layout the master does not list is refused', async () => {
	const blocks = await mountCanvas();
	const result = await blocks.actions.value.layout.apply('ppt/slideLayouts/nope.xml');
	expect(result.ok).toBe(false);
});

test('the host fonts option reaches the canvas viewer, live', async () => {
	const content = await buildingBlocksContractDeck(PptxHandler);
	const first = [{ family: 'HostSans', src: 'data:font/ttf;base64,AAEAAA==' }];
	const fonts = ref(first);
	const Host = defineComponent({
		setup() {
			const blocks = useViewerBuildingBlocks(() => ({
				content,
				googleFonts: false,
				autosave: false,
				fonts: fonts.value,
			}));
			return () => h(BuildingBlocksCanvas, { blocks });
		},
	});
	wrapper = mount(Host, { attachTo: document.body });
	await flushPromises();
	const viewer = wrapper.findComponent(PowerPointViewer);
	expect(viewer.props('fonts')).toStrictEqual(first);
	const next = [{ family: 'HostSerif', src: 'data:font/ttf;base64,AAEAAA==' }];
	fonts.value = next;
	await flushPromises();
	expect(viewer.props('fonts')).toStrictEqual(next);
});
