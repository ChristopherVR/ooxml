import JSZip from 'jszip';
// @vitest-environment happy-dom
/**
 * React's `useViewerBuildingBlocks` against the building-blocks parity contract every binding
 * passes (`packages/shared/test-utils/building-blocks-contract.mjs`).
 */
import { PptxHandler } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { expect, test, vi } from 'vitest';
import * as Y from 'yjs';

import { runBuildingBlocksContract } from '../../../../shared/test-utils/building-blocks-contract.mjs';
import type { BuildingBlocksContractOptions } from '../../../../shared/test-utils/building-blocks-contract.mjs';
import {
	runShowFullScreenContract,
	runShowInkContract,
} from '../../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import type { ShowInkContractHarness } from '../../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import { runExternalContentContract } from '../../../../shared/test-utils/external-content-contract.mjs';
import type { ExternalContentContractHarness } from '../../../../shared/test-utils/external-content-contract.mjs';
import { ExternalContentBar } from '../components/ExternalContentBar';
import { SlideCanvas } from '../components/SlideCanvas';
import { useViewerBuildingBlocks } from './useViewerBuildingBlocks';
import type { ViewerBuildingBlocksResult } from './useViewerBuildingBlocks';

(globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT =
	true;

function reactHarness(): ExternalContentContractHarness & ShowInkContractHarness {
	let root: Root | undefined;
	let latest: ViewerBuildingBlocksResult | undefined;
	function Harness({ options }: { options: BuildingBlocksContractOptions }) {
		const blocks = useViewerBuildingBlocks({ ...options, autosaveEnabled: false });
		latest = blocks;
		const { externalContent } = blocks;
		return (
			<div>
				{externalContent.barVisible && (
					<ExternalContentBar onEnable={externalContent.enable} onClose={externalContent.close} />
				)}
				<SlideCanvas {...blocks.canvasProps} />
			</div>
		);
	}
	const render = async (options: BuildingBlocksContractOptions) => {
		await act(async () => root!.render(<Harness options={options} />));
	};
	return {
		name: 'react',
		toolbar: false,
		async mount(host, options) {
			root = createRoot(host);
			await render(options);
		},
		update: render,
		actions: () => latest!.actions,
		externalContent: () => latest!.externalContent,
		slides: () => latest!.slidesPaneProps.slides,
		state: () => ({
			mode: latest!.mode,
			loading: latest!.loading,
			error: latest!.error,
			slideCount: latest!.slidesPaneProps.slides.length,
			shellState: latest!.shellState,
			collaborationState: latest!.collaborationState,
		}),
		async clickPictures() {
			await act(async () => latest!.toolbarProps.onOpenImagePicker?.());
		},
		async settle() {
			await act(async () => {
				await new Promise<void>((resolve) => {
					setTimeout(resolve, 0);
				});
			});
		},
		destroy: () => act(() => root?.unmount()),
		// The blocks run the show in the page; the full screen is the host's own element.
		startShow: (host) =>
			act(async () => {
				await host.requestFullscreen?.().catch(() => undefined);
				latest!.toolbarProps.onSetMode('present');
			}),
	};
}

test('passes the shared security bar contract', async () => {
	await runExternalContentContract({
		harness: reactHarness(),
		expect,
		Handler: PptxHandler,
		JSZip,
	});
}, 60000);

test('draws the ink of a show and asks about it', async () => {
	await runShowInkContract({ harness: reactHarness(), expect, Handler: PptxHandler });
}, 60000);

test('draws and keeps the ink of a show in full screen', async () => {
	await runShowInkContract({
		harness: reactHarness(),
		expect,
		Handler: PptxHandler,
		fullScreen: true,
	});
}, 60000);

test.each([false, true])(
	'ends only the full screen of the show (refused: %s)',
	async (refused) => {
		await runShowFullScreenContract({
			harness: reactHarness(),
			expect,
			Handler: PptxHandler,
			refused,
		});
	},
	60000,
);

test('asks nothing about the ink of a show in a read-only deck', async () => {
	await runShowInkContract({
		harness: reactHarness(),
		expect,
		Handler: PptxHandler,
		canEdit: false,
	});
}, 60000);

test('passes the shared building-blocks contract', async () => {
	await runBuildingBlocksContract({ harness: reactHarness(), expect, vi, Handler: PptxHandler, Y });
}, 60000);
