// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes the tables nested in a table cell: patched in place, created, or placed anew when a
// comparison shows one inserted or deleted whole.
import { cellSourceBlocks } from './cell-blocks';
import type { Block, Table, TableCell } from './model';
import { flatBlocks } from './parse-content-control';
import { placeControlledById } from './write-block-placement';
import { createTable } from './write-new-table';
import { writeTablePropertyRevisions, writeTrackedTable } from './write-property-revisions';
import type { ParagraphWriter } from './write-table-structure';
import { makeW, named, type XmlDocument, type XmlElement } from './xml';

/** `writeTable` of write-table.ts, passed in to keep the modules acyclic. */
export type TableWriter = (
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base: Table | undefined,
	writeParagraph: ParagraphWriter,
	nested?: boolean,
) => XmlElement;

/**
 * Writes the tables of a cell whose paragraphs are already written: one the source cell had is
 * patched in its node, any other written whole, and each goes where the model has it among the
 * paragraphs, inside the content controls around it.
 */
export function writeNestedTables(
	doc: XmlDocument,
	tc: XmlElement,
	cell: TableCell,
	base: TableCell | undefined,
	writeParagraph: ParagraphWriter,
	writeTable: TableWriter,
): void {
	const tables = (blocks: readonly Block[] | undefined) =>
		(blocks ?? []).filter((block): block is Table => block.type === 'table');
	const before = tables(base?.sourceBlocks);
	const blocks = cellSourceBlocks(cell);
	if (!before.length && !tables(blocks).length) return;
	const flat = flatBlocks(tc);
	const elements = (name: string) =>
		flat.flatMap(({ element }) => (named(element, name) ? [element] : []));
	const nodes = elements('tbl');
	const paragraphs = elements('p');
	const kept = new Map(before.map((table, index) => [table.id, { table, node: nodes[index] }]));
	const written = blocks.map((block) => {
		if (block.type === 'paragraph') return paragraphs.shift()!;
		const source = kept.get(block.id);
		const node = source?.node;
		if (node)
			return writeTrackedTable(doc, block, node, source.table, (resolved) =>
				writeTable(doc, resolved, node, source.table, writeParagraph, true),
			);
		const table = createTable(doc, block, Math.max(1, cell.widthTwips ?? 0), writeParagraph);
		writeTablePropertyRevisions(doc, block, table, undefined, undefined);
		return table;
	});
	if (
		written.length !== flat.length ||
		written.some((node, index) => node !== flat[index]!.element) ||
		flat.some(({ sdt }) => sdt) ||
		blocks.some((block) => block.contentControl)
	)
		placeControlledById(doc, tc, flat, blocks, written, null);
	// Word requires a paragraph after a table that ends a cell.
	const last = flatBlocks(tc).at(-1);
	if (last && named(last.element, 'tbl')) tc.appendChild(makeW(doc, 'p'));
}
