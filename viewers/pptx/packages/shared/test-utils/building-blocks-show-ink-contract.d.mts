import type { PptxHandler } from 'pptx-viewer-core';

import type { BuildingBlocksContractHarness } from './building-blocks-contract.mjs';

/** A building-blocks harness that can start a slide show over the blocks in `host`. */
export interface ShowInkContractHarness extends BuildingBlocksContractHarness {
	slides(): readonly { elements: readonly { type: string }[] }[];
	startShow(host: HTMLElement): Promise<void>;
}

export function runShowInkContract(input: {
	harness: ShowInkContractHarness;
	expect: (actual: unknown, message?: string) => unknown;
	Handler: typeof PptxHandler;
	/** Whether the blocks may edit the deck, and so keep the ink. Yes when left out. */
	canEdit?: boolean;
	/** Whether the browser has full screen and grants it. No when left out. */
	fullScreen?: boolean;
}): Promise<void>;

/** A show in a host page that fills the screen; `refused`: one the browser gives no full screen. */
export function runShowFullScreenContract(input: {
	harness: ShowInkContractHarness;
	expect: (actual: unknown, message?: string) => unknown;
	Handler: typeof PptxHandler;
	refused?: boolean;
}): Promise<void>;
