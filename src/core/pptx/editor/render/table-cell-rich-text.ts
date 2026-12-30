/**
 * table-cell-rich-text.ts: a table cell's text as rich segments, the same
 * `TextSegment` model shape text uses, so cell editing keeps (and can change)
 * per-run formatting instead of flattening the cell to one string.
 *
 * A loaded cell carries its runs as `textRuns` (sizes in points); an edited
 * cell gets `textSegments` (sizes in px, as in shape text), which the save
 * writes as `a:p`/`a:r` through the shape text writer while `text` still
 * spells them (`tableCellSegmentsForSave`). {@link withCellSegments} keeps
 * `text`, `textSegments`, `textRuns` and `paragraphs` in step so the renderer
 * (which paints `textRuns`) and the save agree.
 *
 * @module render/table-cell-rich-text
 */
import type {
	PptxTableCell,
	PptxTableCellParagraph,
	TablePptxElement,
	TextSegment,
	XmlObject,
} from 'ooxml-core/pptx';
import { extractTableCellParagraphs } from '../../core/core/builders/table-cell-paragraphs';
import { ensureArray } from '../../core/core/runtime/table-structural-helpers';
import { updateCellTextInRawXml } from '../../core/core/runtime/table-cell-rawxml-ops';

import { tableCellSegmentsText } from '../../core/core/runtime/table-cell-segments-xml';
import { cellRunsFromSegments, tableCellRunSegments } from '../../core/utils/table-cell-segments';
import { pairTableCellSource, tableCellSourceXml } from './table-cell-source';

export { cellRunSegmentStyle, cellRunsFromSegments } from '../../core/utils/table-cell-segments';

/**
 * A cell's text as segments: its own `textSegments` when they still spell its
 * text, else its loaded runs, else its flat text in the cell's run style.
 * Each paragraph's first segment carries that paragraph's layout. Given the
 * cell's source markup (`tableCellSourceXml`), each segment also carries the
 * run it was read from (`TextSegment.tableRun`) and each paragraph its `a:p`,
 * so saving the edit keeps the markup this model does not type.
 */
export function tableCellSegments(cell: PptxTableCell, cellXml?: XmlObject): TextSegment[] {
	if (cell.textSegments?.length && tableCellSegmentsText(cell.textSegments) === cell.text) {
		return cell.textSegments.map((segment) => ({ ...segment, style: { ...segment.style } }));
	}
	// An empty cell is read without its paragraph, which what is typed there still goes on with.
	const isEmpty = !cell.textRuns?.length && !cell.text;
	const source =
		cell.textRuns?.length || isEmpty
			? pairTableCellSource(cell.textRuns ?? [], cellXml)
			: undefined;
	const paragraphs =
		cell.paragraphs ??
		(source && isEmpty
			? extractTableCellParagraphs(cellXml, {
					ensureArray: (value) => ensureArray(value as XmlObject | XmlObject[] | undefined),
				})
			: undefined);
	return tableCellRunSegments(cell, source, paragraphs);
}

/**
 * Give a cell new rich content. `text` is derived from the segments exactly as
 * the save checks it, so the segments are what gets written; `textRuns` paint
 * them; `paragraphs` keep one layout entry per paragraph, taken from each
 * paragraph's first segment (falling back to the cell's existing entry).
 */
export function withCellSegments(cell: PptxTableCell, segments: TextSegment[]): PptxTableCell {
	const next: PptxTableCell = {
		...cell,
		text: tableCellSegmentsText(segments),
		textSegments: segments,
		textRuns: cellRunsFromSegments(segments),
	};
	// Renderers read an unset run flag as "inherit the cell's", so a format
	// turned off in the edit is turned off on the cell, where `false` wins over
	// a table style's bold header (runs set on still paint on).
	for (const key of ['bold', 'italic', 'underline'] as const) {
		if (segments.some((segment) => segment.text && segment.style?.[key] === false)) {
			next.style = { ...next.style, [key]: false };
		}
	}
	if (cell.paragraphs) {
		const paragraphs: PptxTableCellParagraph[] = [];
		let atStart = true;
		for (const segment of segments) {
			if (segment.isParagraphBreak) {
				atStart = true;
				continue;
			}
			if (atStart) {
				const own = segment.paragraphProperties as PptxTableCellParagraph | undefined;
				paragraphs.push({ ...(own ?? cell.paragraphs[paragraphs.length] ?? {}) });
				atStart = false;
			}
		}
		next.paragraphs = paragraphs;
	}
	return next;
}

/** Whether two segment lists spell and style the same content. */
export function sameCellSegments(a: readonly TextSegment[], b: readonly TextSegment[]): boolean {
	// The source markup a segment carries is not content: compare what it spells.
	const content = (segments: readonly TextSegment[]) =>
		JSON.stringify(segments, (key, value) =>
			key === 'tableRun' || key === 'tableParagraph' ? undefined : value,
		);
	return content(a) === content(b);
}

/**
 * Return a new table element with one cell's rich content replaced, or the
 * element itself when the cell does not exist or nothing changed (so leaving
 * a cell unedited writes nothing).
 */
export function setCellSegments(
	element: TablePptxElement,
	rowIndex: number,
	colIndex: number,
	segments: TextSegment[],
): TablePptxElement {
	const tableData = element.tableData;
	const cell = tableData?.rows[rowIndex]?.cells[colIndex];
	if (!tableData || !cell) {
		return element;
	}
	if (
		sameCellSegments(
			tableCellSegments(cell, tableCellSourceXml(element, rowIndex, colIndex)),
			segments,
		)
	) {
		return element;
	}
	const rows = tableData.rows.map((row, ri) =>
		ri !== rowIndex
			? row
			: {
					...row,
					cells: row.cells.map((item, ci) =>
						ci === colIndex ? withCellSegments(item, segments) : item,
					),
				},
	);
	return { ...element, tableData: { ...tableData, rows } };
}

/**
 * {@link setCellSegments} on an element, keeping `rawXml` in step with the
 * flat text so every reader of the markup sees the edit (the save rewrites
 * the cell's `a:txBody` from the segments).
 */
export function setTableElementCellSegments(
	element: TablePptxElement,
	rowIndex: number,
	colIndex: number,
	segments: TextSegment[],
): TablePptxElement {
	const updated = setCellSegments(element, rowIndex, colIndex, segments);
	if (updated === element || !element.rawXml) {
		return updated;
	}
	const text = updated.tableData?.rows[rowIndex]?.cells[colIndex]?.text ?? '';
	const rawXml = updateCellTextInRawXml(element, rowIndex, colIndex, text);
	return rawXml ? { ...updated, rawXml } : updated;
}
