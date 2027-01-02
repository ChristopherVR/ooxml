// @vitest-own-worker: mounts the real editor state.
import JSZip from 'jszip';
import { PptxHandler } from 'pptx-viewer-core';
import { flushSync, mount, tick, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { restorePackageRoom } from '../../../../../../src/core/pptx/__tests__/helpers/package-collaboration';
import {
	buildingBlocksContractDeck,
	runBuildingBlocksContract,
} from '../../../shared/test-utils/building-blocks-contract.mjs';
import type { BuildingBlocksContractOptions } from '../../../shared/test-utils/building-blocks-contract.mjs';
import {
	runShowFullScreenContract,
	runShowInkContract,
} from '../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import type { ShowInkContractHarness } from '../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import { runExternalContentContract } from '../../../shared/test-utils/external-content-contract.mjs';
import type { ExternalContentContractHarness } from '../../../shared/test-utils/external-content-contract.mjs';
import BuildingBlocksHarness from './BuildingBlocksHarness.svelte';
import type { ViewerBuildingBlocks, ViewerBuildingBlocksOptions } from './types';

const settle = async () => {
	for (let i = 0; i < 4; i++) {
		await new Promise<void>((resolve) => {
			setTimeout(resolve, 0);
		});
		flushSync();
		await tick();
	}
};

/** Options as `$state`, so a host-style update re-runs every reader. */
class ReactiveOptions {
	value = $state.raw<ViewerBuildingBlocksOptions>({});
	constructor(initial: ViewerBuildingBlocksOptions) {
		this.value = initial;
	}
}

const cleanups: Array<() => void> = [];

/** Mount the three blocks into `target`; returns the blocks and the option setter. */
function mountBlocks(target: HTMLElement, initial: ViewerBuildingBlocksOptions) {
	const options = new ReactiveOptions(initial);
	let blocks: ViewerBuildingBlocks | undefined;
	const component = mount(BuildingBlocksHarness, {
		target,
		props: {
			getOptions: () => options.value,
			onblocks: (created: ViewerBuildingBlocks) => {
				blocks = created;
			},
		},
	});
	cleanups.push(() => void unmount(component));
	return {
		blocks: () => blocks!,
		set: (next: ViewerBuildingBlocksOptions) => {
			options.value = next;
		},
	};
}

function svelteHarness(): ExternalContentContractHarness & ShowInkContractHarness {
	let mounted: ReturnType<typeof mountBlocks> | undefined;
	let host: HTMLElement | undefined;
	return {
		name: 'svelte',
		toolbar: true,
		async mount(target: HTMLElement, initial: BuildingBlocksContractOptions) {
			host = target;
			mounted = mountBlocks(target, { ...initial });
			await settle();
		},
		async update(next: BuildingBlocksContractOptions) {
			mounted!.set({ ...next });
			await settle();
		},
		actions: () => mounted!.blocks().actions,
		state: () => mounted!.blocks().state,
		externalContent: () => mounted!.blocks().externalContent,
		slides: () => mounted!.blocks().viewerState.editor.slides,
		async clickPictures() {
			host!.querySelector<HTMLButtonElement>('[data-control="insertImage"]')!.click();
			await settle();
		},
		settle,
		destroy: () => mounted?.blocks().destroy(),
		async startShow() {
			mounted!.blocks().viewerState.onFullscreenToggle();
			await settle();
		},
	};
}

afterEach(() => {
	for (const cleanup of cleanups.splice(0)) {
		cleanup();
	}
	document.body.replaceChildren();
});

describe('svelte building blocks', () => {
	it('passes the shared building-blocks contract', async () => {
		await runBuildingBlocksContract({
			harness: svelteHarness(),
			expect,
			vi,
			Handler: PptxHandler,
			Y,
		});
	}, 60000);

	it('paints the restored package room background in the stock canvas and rail', async () => {
		const room = await restorePackageRoom();
		const before = Y.encodeStateAsUpdate(room.doc);
		const target = document.createElement('div');
		document.body.append(target);
		try {
			const { blocks } = mountBlocks(target, {
				content: room.content,
				collaboration: room.config,
				googleFonts: false,
			});
			await vi.waitFor(
				async () => {
					await settle();
					for (const surface of ['canvas', 'slides-pane']) {
						const block = target.querySelector(`[data-pptx-block="${surface}"]`);
						expect(block?.textContent).toContain('Title 2');
						expect(block?.textContent).not.toContain('Title 1');
						expect(
							block?.querySelector('[style*="background-image"]')?.getAttribute('style'),
						).toMatch(/url\(["']?(?:blob:|data:image\/)/u);
					}
				},
				{ timeout: 5000 },
			);
			expect(
				blocks().viewerState.editor.slides.map(({ id, backgroundImage }) => ({
					id,
					backgroundImage,
				})),
			).toEqual([{ id: room.slide.id, backgroundImage: undefined }]);
			expect(Y.encodeStateAsUpdate(room.doc)).toEqual(before);
		} finally {
			for (const cleanup of cleanups.splice(0)) cleanup();
			room.dispose();
		}
	});

	it('draws the ink of a show and asks about it', async () => {
		await runShowInkContract({ harness: svelteHarness(), expect, Handler: PptxHandler });
	}, 60000);

	it('draws and keeps the ink of a show in full screen', async () => {
		await runShowInkContract({
			harness: svelteHarness(),
			expect,
			Handler: PptxHandler,
			fullScreen: true,
		});
	}, 60000);

	it.each([false, true])(
		'ends only the full screen of the show (refused: %s)',
		async (refused) => {
			await runShowFullScreenContract({
				harness: svelteHarness(),
				expect,
				Handler: PptxHandler,
				refused,
			});
		},
		60000,
	);

	it('asks nothing about the ink of a show in a read-only deck', async () => {
		await runShowInkContract({
			harness: svelteHarness(),
			expect,
			Handler: PptxHandler,
			canEdit: false,
		});
	}, 60000);

	it('passes the shared security bar contract', async () => {
		await runExternalContentContract({
			harness: svelteHarness(),
			expect,
			Handler: PptxHandler,
			JSZip,
		});
	}, 60000);

	it('locks the Trust Center settings from googleFonts and allowExternalContent live', async () => {
		const content = await buildingBlocksContractDeck(PptxHandler);
		const target = document.createElement('div');
		document.body.append(target);
		const { blocks, set } = mountBlocks(target, { content, canEdit: true });
		await vi.waitFor(() => expect(blocks().state.slideCount).toBe(2), { timeout: 20000 });
		const viewerState = blocks().viewerState;
		const locked = () => ({
			fonts: viewerState.optionsState.isLocked('trust', 'allowFontDownloads'),
			external: viewerState.optionsState.isLocked('trust', 'allowExternalContent'),
		});
		expect(locked()).toEqual({ fonts: false, external: false });
		set({ content, canEdit: true, googleFonts: false, allowExternalContent: false });
		await settle();
		expect(locked()).toEqual({ fonts: true, external: true });
		set({ content, canEdit: true });
		await settle();
		expect(locked()).toEqual({ fonts: false, external: false });
		expect(blocks().viewerState).toBe(viewerState);
		expect(blocks().state.slideCount).toBe(2);
	}, 40000);

	it('registers the host fonts option live and lists its families in the font pickers', async () => {
		const added: string[] = [];
		const removed: string[] = [];
		const events = new EventTarget();
		const set = {
			add: (face: { family: string }) => void added.push(face.family),
			delete: (face: { family: string }) => void removed.push(face.family),
			has: () => false,
			forEach: () => undefined,
			check: () => false,
			load: () => Promise.resolve([]),
			addEventListener: events.addEventListener.bind(events),
			removeEventListener: events.removeEventListener.bind(events),
			dispatchEvent: events.dispatchEvent.bind(events),
		};
		const ownFonts = Object.getOwnPropertyDescriptor(document, 'fonts');
		vi.stubGlobal(
			'FontFace',
			class {
				status = 'unloaded';
				constructor(readonly family: string) {}
				load = () => Promise.resolve(this);
			},
		);
		Object.defineProperty(document, 'fonts', { configurable: true, value: set });
		try {
			const target = document.createElement('div');
			document.body.append(target);
			const first = [{ family: 'HostSans', src: 'data:font/ttf;base64,AAEAAA==' }];
			const { blocks, set: setOptions } = mountBlocks(target, { fonts: first });
			await vi.waitFor(() => expect(added).toStrictEqual(['HostSans']));
			await vi.waitFor(() =>
				expect(blocks().viewerState.editor.pickerFontFamilies).toStrictEqual(['HostSans']),
			);
			setOptions({ fonts: [{ family: 'HostSerif', src: 'data:font/ttf;base64,AAEAAA==' }] });
			await settle();
			await vi.waitFor(() => expect(added).toStrictEqual(['HostSans', 'HostSerif']));
			expect(removed).toStrictEqual(['HostSans']);
			expect(blocks().viewerState.editor.pickerFontFamilies).toStrictEqual(['HostSerif']);
			for (const cleanup of cleanups.splice(0)) {
				cleanup();
			}
			expect(removed).toStrictEqual(['HostSans', 'HostSerif']);
		} finally {
			vi.unstubAllGlobals();
			if (ownFonts) {
				Object.defineProperty(document, 'fonts', ownFonts);
			} else {
				delete (document as { fonts?: unknown }).fonts;
			}
		}
	});

	it('mounts no ribbon, status bar or dialogs and reports not-ready before a deck loads', async () => {
		const target = document.createElement('div');
		document.body.append(target);
		const { blocks } = mountBlocks(target, { canEdit: true });
		await settle();
		expect(blocks().actions.availability.insertImage.available).toBeFalsy();
		expect(blocks().state).toMatchObject({ slideCount: 0, slideIndex: -1 });
		expect(target.querySelector('[data-pptx-block="canvas"]')).not.toBeNull();
		expect(target.querySelector('[data-pptx-block="toolbar"]')).not.toBeNull();
		expect(target.querySelector('[data-pptx-block="slides-pane"]')).not.toBeNull();
		expect(target.querySelector('[data-pptx-chrome="ribbon"]')).toBeNull();
		expect(target.querySelector('[role="dialog"]')).toBeNull();
	});

	it('turns the canvas find chord and the shortcut flag into host state', async () => {
		const content = await buildingBlocksContractDeck(PptxHandler);
		const target = document.createElement('div');
		document.body.append(target);
		const onRequest = vi.fn();
		const { blocks } = mountBlocks(target, { content, canEdit: true, onRequest });
		await vi.waitFor(() => expect(blocks().state.slideCount).toBe(2), { timeout: 20000 });
		const first = blocks().viewerState.activeSlide?.elements[0];
		blocks().viewerState.editor.select(first!.id);
		await settle();
		blocks().viewerState.controller.openHyperlink();
		await settle();
		expect(onRequest).toHaveBeenCalledWith({ kind: 'hyperlink' });
		blocks().actions.cancel();
		blocks().viewerState.parityUi.shortcutsOpen = true;
		await settle();
		expect(blocks().actions.pending).toMatchObject({ kind: 'shortcuts', open: true });
		blocks().actions.cancel();
		await settle();
		expect(blocks().viewerState.parityUi.shortcutsOpen).toBeFalsy();
		blocks().viewerState.findReplace.toggle();
		await settle();
		expect(blocks().actions.findReplace.open).toBeTruthy();
		expect(blocks().toolbar.find((group) => group.id === 'editing')?.controls[0]).toMatchObject({
			id: 'find',
			pressed: true,
		});
	}, 40000);

	it('marks the matched find text and applies hidden toolbar actions live', async () => {
		const content = await buildingBlocksContractDeck(PptxHandler);
		const target = document.createElement('div');
		document.body.append(target);
		const { blocks, set } = mountBlocks(target, { content, canEdit: true });
		await vi.waitFor(() => expect(blocks().state.slideCount).toBe(2), { timeout: 20000 });
		expect(target.querySelector('[data-control="undo"]')).not.toBeNull();
		set({ content, canEdit: true, hiddenActions: ['undo', 'redo'] });
		await settle();
		expect(target.querySelector('[data-control="undo"]')).toBeNull();
		expect(blocks().state.slideCount).toBe(2);
		blocks().actions.findReplace.setOpen(true);
		blocks().actions.findReplace.setQuery('alpha');
		const marks = () =>
			[...target.querySelectorAll('mark[data-pptx-find-match]')].map((mark) => [
				mark.getAttribute('data-pptx-find-match'),
				mark.textContent,
			]);
		await vi.waitFor(
			() =>
				expect(marks()).toEqual([
					['current', 'Alpha'],
					['match', 'alpha'],
				]),
			{ timeout: 5000 },
		);
		blocks().actions.findReplace.next();
		await vi.waitFor(() =>
			expect(marks()).toEqual([
				['match', 'Alpha'],
				['current', 'alpha'],
			]),
		);
		blocks().actions.findReplace.setOpen(false);
		await vi.waitFor(() => expect(target.querySelector('[data-pptx-find-match]')).toBeNull());
	}, 40000);
});
