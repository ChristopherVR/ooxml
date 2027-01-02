// @vitest-own-worker: mounts a full viewer.
import JSZip from 'jszip';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import {
	buildingBlocksContractDeck,
	runBuildingBlocksContract,
} from '../../../shared/test-utils/building-blocks-contract.mjs';
import {
	runShowFullScreenContract,
	runShowInkContract,
} from '../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import type { ShowInkContractHarness } from '../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import { runExternalContentContract } from '../../../shared/test-utils/external-content-contract.mjs';
import type { ExternalContentContractHarness } from '../../../shared/test-utils/external-content-contract.mjs';
import { createViewerBuildingBlocks } from './create-viewer-building-blocks';
import type { ViewerBuildingBlocks, ViewerBuildingBlocksOptions } from './types';

const tick = () =>
	new Promise<void>((resolve) => {
		setTimeout(resolve, 0);
	});

function vanillaHarness(): ExternalContentContractHarness & ShowInkContractHarness {
	let blocks: ViewerBuildingBlocks | undefined;
	let host: HTMLElement | undefined;
	return {
		name: 'vanilla',
		toolbar: true,
		async mount(target, options) {
			host = target;
			// The contract's room is structural; it is a `CollaborationInput`.
			blocks = createViewerBuildingBlocks(options as ViewerBuildingBlocksOptions);
			const bar = document.createElement('div');
			const toolbar = document.createElement('div');
			const pane = document.createElement('div');
			const canvas = document.createElement('div');
			target.append(bar, toolbar, pane, canvas);
			blocks.mountExternalContentBar(bar);
			blocks.mountToolbar(toolbar);
			blocks.mountSlidesPane(pane);
			blocks.mountCanvas(canvas);
			await tick();
		},
		async update(options) {
			blocks!.update(options as ViewerBuildingBlocksOptions);
			await tick();
		},
		actions: () => blocks!.actions,
		state: () => blocks!.getState(),
		externalContent: () => blocks!.externalContent,
		slides: () => blocks!.viewer?.store.get().slides ?? [],
		async clickPictures() {
			host!.querySelector<HTMLButtonElement>('[data-control="insertImage"]')!.click();
			await tick();
		},
		settle: tick,
		destroy: () => blocks?.destroy(),
		async startShow(host) {
			host
				.querySelector('[data-pptx-viewport]')!
				.dispatchEvent(
					new KeyboardEvent('keydown', { key: 'F5', bubbles: true, cancelable: true }),
				);
			await tick();
		},
	};
}

afterEach(() => {
	document.body.replaceChildren();
});

describe('vanilla building blocks', () => {
	it('passes the shared building-blocks contract', async () => {
		await runBuildingBlocksContract({
			harness: vanillaHarness(),
			expect,
			vi,
			Handler: PptxHandler,
			Y,
		});
	}, 60000);

	it('draws the ink of a show and asks about it', async () => {
		await runShowInkContract({ harness: vanillaHarness(), expect, Handler: PptxHandler });
	}, 60000);

	it('draws and keeps the ink of a show in full screen', async () => {
		await runShowInkContract({
			harness: vanillaHarness(),
			expect,
			Handler: PptxHandler,
			fullScreen: true,
		});
	}, 60000);

	it.each([false, true])(
		'ends only the full screen of the show (refused: %s)',
		async (refused) => {
			await runShowFullScreenContract({
				harness: vanillaHarness(),
				expect,
				Handler: PptxHandler,
				refused,
			});
		},
		60000,
	);

	it('asks nothing about the ink of a show in a read-only deck', async () => {
		await runShowInkContract({
			harness: vanillaHarness(),
			expect,
			Handler: PptxHandler,
			canEdit: false,
		});
	}, 60000);

	it('passes the shared security bar contract', async () => {
		await runExternalContentContract({
			harness: vanillaHarness(),
			expect,
			Handler: PptxHandler,
			JSZip,
		});
	}, 60000);

	it('mounts no ribbon, thumbnails or dialogs, and reports not-ready before the canvas', async () => {
		const content = await buildingBlocksContractDeck(PptxHandler);
		const blocks = createViewerBuildingBlocks({ content, canEdit: true });
		expect(blocks.viewer).toBeNull();
		expect(blocks.actions.availability.insertImage.reason).toBe('not-ready');
		expect(blocks.getState()).toMatchObject({ mode: 'preview', loading: true, slideCount: 0 });
		const canvas = document.createElement('div');
		document.body.append(canvas);
		const listener = vi.fn();
		blocks.subscribe(listener);
		const dispose = blocks.mountCanvas(canvas);
		await vi.waitFor(() => expect(blocks.getState().slideCount).toBe(2));
		expect(listener).toHaveBeenCalledWith();
		expect(canvas.querySelector('[data-pptx-viewport]')).not.toBeNull();
		expect(canvas.querySelector('.pptxv-ribbon')).toBeNull();
		expect(canvas.querySelector('.pptxv-thumbnails')).toBeNull();
		dispose();
		expect(blocks.viewer).toBeNull();
		expect(canvas.childElementCount).toBe(0);
		blocks.destroy();
	}, 30000);

	it('turns the canvas find chord into the host find bar', async () => {
		const content = await buildingBlocksContractDeck(PptxHandler);
		const blocks = createViewerBuildingBlocks({ content, canEdit: true });
		const canvas = document.createElement('div');
		document.body.append(canvas);
		blocks.mountCanvas(canvas);
		await vi.waitFor(() => expect(blocks.getState().slideCount).toBe(2));
		const internals = blocks.viewer as unknown as {
			requestHostDialog(request: { kind: 'find' }): boolean;
		};
		expect(internals.requestHostDialog({ kind: 'find' })).toBe(true);
		expect(blocks.actions.findReplace.open).toBe(true);
		blocks.destroy();
	}, 30000);
});
