import type { DocumentStorage, LiveStatus, PowerPointViewerAPI } from 'ooxml-ui/pptx';
import type { PptxHandler } from 'pptx-viewer-core';

export interface LiveChangesMountOptions {
	content: Uint8Array;
	fileName: string;
	autosave: boolean;
	canEdit: boolean;
	storage: DocumentStorage;
	onLiveStatus: (status: LiveStatus) => void;
}

export interface LiveChangesViewer {
	/** The handle as it is now. */
	api(): PowerPointViewerAPI | null | undefined;
	/** The element that holds the viewer. */
	root: ParentNode;
	unmount(): void | Promise<void>;
}

/** Declares the suite; call it at the top level of a test file with Vitest's globals on. */
export function describeLiveChanges(input: {
	mount(options: LiveChangesMountOptions): Promise<LiveChangesViewer>;
	/** A turn of the event loop, with what the framework has to do in it. */
	settle(): Promise<void>;
	Handler: typeof PptxHandler;
}): void;
