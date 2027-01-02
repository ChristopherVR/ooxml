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
}): Promise<void>;
