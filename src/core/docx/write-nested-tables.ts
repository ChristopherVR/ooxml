// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes the tables nested in a table cell: patched in place, created, or placed anew when a
// comparison shows one inserted or deleted whole.
import type { Block, Table, TableCell } from './model';
import { createTable } from './write-new-table';
import { writeTablePropertyRevisions, writeTrackedTable } from './write-property-revisions';
import type { ParagraphWriter } from './write-table-structure';
import { children, isElement, makeW, named, type XmlDocument, type XmlElement } from './xml';

/** `writeTable` of write-table.ts, passed in to keep the modules acyclic. */
export type TableWriter = (
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base: Table | undefined,
	writeParagraph: ParagraphWriter,
	nested?: boolean,
) => XmlElement;

/** Patch edited paragraphs of tables nested in a cell back into their untouched source XML. */
export function writeNestedTables(
	doc: XmlDocument,
	tc: XmlElement,
	cell: TableCell,
	base: TableCell | undefined,
	writeParagraph: ParagraphWriter,
	writeTable: TableWriter,
): void {
	const tables = (blocks: Block[] | undefined) =>
		(blocks ?? []).filter((block): block is Table => block.type === 'table');
	const next = tables(cell.sourceBlocks);
	const before = tables(base?.sourceBlocks);
	const nodes = children(tc, 'tbl');
	if (!base && !nodes.length && next.length) {
		const written = children(tc, 'p');
		const paragraphs = new Map(
			cell.paragraphs.map((paragraph, index) => [paragraph.id, written[index]]),
		);
		let before: XmlElement | null = null;
		for (const block of [...cell.sourceBlocks!].reverse()) {
			if (block.type === 'paragraph') before = paragraphs.get(block.id) ?? before;
			else {
				const table = newNestedTable(doc, block, cell, writeParagraph);
				tc.insertBefore(table, before);
				before = table;
			}
		}
		// Word requires a paragraph after a table that ends a cell.
		if (cell.sourceBlocks!.at(-1)?.type === 'table') tc.appendChild(makeW(doc, 'p'));
		return;
	}
	if (
		base &&
		(next.length !== before.length || next.some((table, index) => table.id !== before[index]?.id))
	) {
		placeNestedTables(doc, tc, cell, before, nodes, writeParagraph, writeTable);
		return;
	}
	next.forEach((table, index) => {
		const node = nodes[index];
		const base = before[index];
		if (node && base)
			writeTrackedTable(doc, table, node, base, (resolved) =>
				writeTable(doc, resolved, node, base, writeParagraph, true),
			);
	});
}

/** A table new to a cell, written whole, with the property change it may carry. */
function newNestedTable(
	doc: XmlDocument,
	table: Table,
	cell: TableCell,
	writeParagraph: ParagraphWriter,
): XmlElement {
	const node = createTable(doc, table, Math.max(1, cell.widthTwips ?? 0), writeParagraph);
	writeTablePropertyRevisions(doc, table, node, undefined, undefined);
	return node;
}

/**
 * Writes a cell's nested tables when some were added or removed (a comparison shows a nested
 * table inserted or deleted whole): each kept table is patched in its node, each new one written,
 * and all placed before the paragraph that follows them in the cell.
 */
function placeNestedTables(
	doc: XmlDocument,
	tc: XmlElement,
	cell: TableCell,
	before: readonly Table[],
	nodes: readonly XmlElement[],
	writeParagraph: ParagraphWriter,
	writeTable: TableWriter,
): void {
	const kept = new Map(before.map((table, index) => [table.id, { table, node: nodes[index] }]));
	for (const node of nodes) node.parentNode?.removeChild(node);
	const written = children(tc, 'p');
	const paragraphs = new Map(
		cell.paragraphs.map((paragraph, index) => [paragraph.id, written[index]]),
	);
	let next: XmlElement | null = null;
	for (const block of [...(cell.sourceBlocks ?? [])].reverse()) {
		if (block.type === 'paragraph') {
			next = paragraphs.get(block.id) ?? next;
			continue;
		}
		const source = kept.get(block.id);
		let node: XmlElement;
		if (source?.node) {
			const existing = source.node;
			node = writeTrackedTable(doc, block, existing, source.table, (resolved) =>
				writeTable(doc, resolved, existing, source.table, writeParagraph, true),
			);
		} else {
			node = newNestedTable(doc, block, cell, writeParagraph);
		}
		tc.insertBefore(node, next);
		next = node;
	}
	// Word requires a paragraph after a table that ends a cell.
	const last = Array.from(tc.childNodes).filter(isElement).at(-1);
	if (last && named(last, 'tbl')) tc.appendChild(makeW(doc, 'p'));
}
