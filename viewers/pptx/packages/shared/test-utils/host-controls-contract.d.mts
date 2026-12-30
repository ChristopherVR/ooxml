import type { PowerPointViewerAPI, RibbonDrawTool } from 'ooxml-ui/pptx';
import type { PptxHandler } from 'pptx-viewer-core';

export interface HostControlsMountOptions {
	content: Uint8Array;
	canEdit: boolean;
	onActiveToolChange: (tool: RibbonDrawTool) => void;
}

export interface MountedHostControls {
	api(): PowerPointViewerAPI | null;
	root: HTMLElement;
	unmount(): void;
}

/** The host's own drawing toolbar and assistant over the viewer handle, in every binding. */
export function describeHostControls(options: {
	Handler: typeof PptxHandler;
	settle(): Promise<void>;
	mount(options: HostControlsMountOptions): MountedHostControls | Promise<MountedHostControls>;
}): void;
