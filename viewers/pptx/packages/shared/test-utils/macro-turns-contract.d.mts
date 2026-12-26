import type { PptxHandler } from 'pptx-viewer-core';

import type { LiveChangesMountOptions, LiveChangesViewer } from './live-changes-contract.mjs';

export interface MacroTurnsMountOptions extends Omit<LiveChangesMountOptions, 'onLiveStatus'> {
	filePath?: string;
	autosaveIntervalMs?: number;
	googleFonts?: boolean;
}

/** Declares the suite; call it at the top level of a test file with Vitest's globals on. */
export function describeMacroTurns(input: {
	mount(options: MacroTurnsMountOptions): Promise<LiveChangesViewer> | LiveChangesViewer;
	/** A turn of the event loop, with what the framework has to do in it. */
	settle(): Promise<void>;
	Handler: typeof PptxHandler;
}): void;
