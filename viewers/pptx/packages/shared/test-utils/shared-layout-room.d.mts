import type { configureViewerCollaborationMedia, writeSlidesToYDoc } from 'ooxml-ui/pptx';
import type { PptxHandler } from 'pptx-viewer-core';
import type { MockInstance } from 'vitest';
import type * as Yjs from 'yjs';

export function sharedLayoutRoom(
	Handler: typeof PptxHandler,
	ui: {
		configureViewerCollaborationMedia: typeof configureViewerCollaborationMedia;
		writeSlidesToYDoc: typeof writeSlidesToYDoc;
	},
	Y: Pick<typeof Yjs, 'Doc' | 'Map' | 'Array' | 'Text' | 'applyUpdate'>,
): Promise<{
	doc: Yjs.Doc;
	handler: PptxHandler;
	addSharedLayout: MockInstance<PptxHandler['addSharedLayout']>;
	arrived(): Promise<string>;
	dispose(): void;
}>;
