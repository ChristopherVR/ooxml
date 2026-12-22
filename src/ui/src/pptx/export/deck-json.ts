/**
 * Deck-as-JSON export helper shared by every binding's "Export as JSON"
 * backstage card. All of the actual serialization lives in core
 * (`PptxJsonConverter`); this module only assembles the download filename and
 * hands the JSON text to the shared blob-download helper, so each binding's
 * wiring stays a one-liner.
 */

import { serializePptxToJson, PPTX_JSON_MIME_TYPE } from 'ooxml-core/pptx';
import type { PptxData } from 'ooxml-core/pptx';

import { isPendingSlide } from '../render/controller/progressive-deck-controller';
import { presentationBaseName } from '../render/presentation-file-kinds';
import { downloadBlob, sanitizeDownloadFilename } from './download-helpers';

/**
 * Derive the download name for a deck-JSON export from the source file name:
 * `deck.pptx` becomes `deck.json`, a missing name becomes `presentation.json`.
 *
 * The stem comes from the shared extension list rather than a local copy of
 * it: a private list here missed legacy binary `.ppt`, so a deck opened from
 * `report.ppt` exported as `report.ppt.json`.
 */
export function deckJsonFileName(sourceName?: string | null): string {
	return sanitizeDownloadFilename(`${presentationBaseName(sourceName)}.json`);
}

/** Build the serialized `pptx-viewer-json` text for a deck. */
export function buildDeckJson(data: PptxData): string {
	return serializePptxToJson(data, { generator: 'pptx-viewer', pretty: true });
}

/**
 * Serialize the deck to `pptx-viewer-json` and trigger a browser download.
 * Returns the filename that was used. Throws for a deck of which not every slide has loaded: a
 * placeholder in the file would read as an empty slide.
 */
export function exportDeckJson(data: PptxData, sourceName?: string | null): string {
	if (data.slides.some(isPendingSlide)) {
		throw new Error('The presentation has not finished loading.');
	}
	const fileName = deckJsonFileName(sourceName);
	const json = buildDeckJson(data);
	downloadBlob(new Blob([json], { type: PPTX_JSON_MIME_TYPE }), fileName);
	return fileName;
}
