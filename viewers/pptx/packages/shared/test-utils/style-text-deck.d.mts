import type {
	ConnectorPptxElement,
	ParsedTableStyleMap,
	PptxHandler,
	TablePptxElement,
} from 'pptx-viewer-core';

export const UNUSUAL_FONT: string;

/** `JSZip` from `jszip`, structurally (each binding passes its own copy). */
export interface StyleTextDeckZip {
	loadAsync(data: Uint8Array): Promise<{
		file(path: string): { async(type: 'string'): Promise<string> } | null;
		file(path: string, data: string): unknown;
		generateAsync(options: { type: 'arraybuffer' }): Promise<ArrayBuffer>;
	}>;
}

export function loadStyleTextDeck(
	Handler: typeof PptxHandler,
	JSZip: StyleTextDeckZip,
): Promise<{
	connector: ConnectorPptxElement;
	table: TablePptxElement;
	tableStyleMap: ParsedTableStyleMap;
}>;
