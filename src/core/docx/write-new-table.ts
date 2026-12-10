// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { cellSourceBlocks } from './cell-blocks';
import type { Block } from './model';
import { buildNewTableProperties, newTableGridWidths, tableColumnCount } from './table-defaults';
import { buildCellProperties, buildRowProperties } from './table-cell-write';
import { twips as twipsOf } from './units';
import { patchTableWritten } from './write-table-extra-properties';
import { wrapNewBlockControls } from './write-block-placement';
import { placeTableControl } from './write-table-controls';
import type { ParagraphWriter } from './write-table-structure';
import { makeW, type XmlDocument, type XmlElement } from './xml';

/** A table new to the package, written whole from the model (its nested tables included). */
export function createTable(
	doc: XmlDocument,
	table: Extract<Block, { type: 'table' }>,
	contentWidthTwips: number,
	writeParagraph: ParagraphWriter,
): XmlElement {
	const node = makeW(doc, 'tbl');
	const { tblPr, tblGrid } = buildNewTableProperties(doc, table, contentWidthTwips);
	node.appendChild(tblPr);
	node.appendChild(tblGrid);
	patchTableWritten(doc, node, table);
	const columns = tableColumnCount(table);
	const grid = newTableGridWidths(table, contentWidthTwips);
	table.rows.forEach((row, rowIndex) => {
		const tr = makeW(doc, 'tr');
		const spanned = row.reduce((sum, cell) => sum + (cell.gridSpan ?? 1), 0);
		const trPr = buildRowProperties(doc, table.rowProperties?.[rowIndex], columns - spanned);
		if (trPr) tr.appendChild(trPr);
		let start = 0;
		for (const cell of row) {
			const tc = makeW(doc, 'tc');
			// Word sizes an AutoFit table without cell widths from its content, ignoring the grid:
			// give each new cell its grid width as its preferred width, as Word's Insert Table does.
			const span = cell.gridSpan ?? 1;
			const gridWidth = grid.slice(start, start + span).reduce((sum, width) => sum + width, 0);
			start += span;
			const tcPr = buildCellProperties(
				doc,
				cell.widthTwips === undefined && cell.widthPercent === undefined && gridWidth > 0
					? { ...cell, widthTwips: twipsOf(gridWidth) }
					: cell,
			);
			if (tcPr) tc.appendChild(tcPr);
			const blocks = cellSourceBlocks(cell);
			const nodes = blocks.map((block) =>
				block.type === 'paragraph'
					? writeParagraph(doc, block, makeW(doc, 'p'), undefined)
					: createTable(doc, block, Math.max(1, gridWidth), writeParagraph),
			);
			for (const written of nodes) tc.appendChild(written);
			// Block controls around paragraphs or tables of the cell, as the body's are wrapped.
			wrapNewBlockControls(doc, blocks, nodes);
			if (!cell.paragraphs.length) tc.appendChild(makeW(doc, 'p'));
			tr.appendChild(tc);
			placeTableControl(doc, tc, cell.contentControl, undefined);
		}
		node.appendChild(tr);
		placeTableControl(doc, tr, table.rowProperties?.[rowIndex]?.contentControl, undefined);
	});
	return node;
}
