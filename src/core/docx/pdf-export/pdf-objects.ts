/** The pictures, charts and shapes a laid-out page draws, for the export to load before painting. */
import type { LayoutBlockBox, LayoutPageBox } from '../layout/index';
import type { DocxPdfPicture } from './pdf-pictures';

export function* blockPictures(blocks: readonly LayoutBlockBox[]): Generator<DocxPdfPicture> {
	for (const block of blocks) {
		if (block.kind === 'paragraph') {
			if (block.turnedText) yield* blockPictures(block.turnedText.boxes);
			for (const line of block.lines)
				for (const fragment of line.fragments) if (fragment.object) yield fragment.object;
		} else
			for (const row of block.rows) {
				for (const cell of row.cells) yield* blockPictures(cell);
				for (const nested of row.cellTables ?? []) yield* blockPictures(nested);
			}
	}
}

/** Drawings and the pictures they contain in their own laid-out text stories. */
export function* pictureTree(pictures: Iterable<DocxPdfPicture>): Generator<DocxPdfPicture> {
	for (const picture of pictures) {
		yield picture;
		if (picture.textBoxLayout) yield* pictureTree(blockPictures(picture.textBoxLayout.blocks));
		for (const child of picture.groupTextBoxes ?? [])
			yield* pictureTree(blockPictures(child.layout.blocks));
	}
}

export function* pagePictures(page: LayoutPageBox): Generator<DocxPdfPicture> {
	for (const column of page.columns) yield* blockPictures(column.blocks);
	for (const note of page.footnotes ?? []) yield* blockPictures(note.blocks ?? note.paragraphs);
	yield* page.floats ?? [];
}
