import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { VbaHostError } from 'ooxml-core/vba/run';
import { bookmarkRanges } from './bookmark-commands';
import { gridOf, keysOf, slotsOf } from './table-restructure';

interface Span {
	start: number;
	end: number;
}
interface BodyTable extends Span {
	rows?: (Span & { columnSpan: number; rowSpan?: number; continuation?: boolean })[][];
}

const mark = '\r\u0007';

/** A vertical continuation has no editor node. Only expand a bounded, complete
 * grid where every such slot can be associated with a visible cell. */
function storySlots(table: ProseMirrorNode) {
	if (!table.attrs.structureEditable && !table.attrs.restructurable) return;
	const height = table.childCount;
	const grid = gridOf(table);
	let count = 0;
	let merged = false;
	if (!height || (grid && grid.length * height > 65_536)) return;
	for (let r = 0; r < height; r++) {
		const row = table.child(r);
		if (row.attrs.properties?.gridBefore || row.attrs.properties?.gridAfter) return;
		for (let i = 0; i < row.childCount; i++) {
			const cell = row.child(i);
			const { colspan, rowspan } = cell.attrs;
			if (
				!Number.isSafeInteger(colspan) ||
				colspan < 1 ||
				!Number.isSafeInteger(rowspan) ||
				rowspan < 1 ||
				rowspan + r > height ||
				((rowspan > 1 || cell.attrs.continueKeys) && keysOf(cell).length !== rowspan - 1)
			)
				return;
			if (colspan > 1 || rowspan > 1) merged = true;
			count += colspan * rowspan;
			if (count > 65_536 || !cell.childCount) return;
			for (let p = 0; p < cell.childCount; p++) if (cell.child(p).type.name !== 'paragraph') return;
		}
	}
	if (!table.attrs.structureEditable && !merged) return;
	const rows = slotsOf(table);
	const width = grid?.length ?? rows[0]!.reduce((n, slot) => n + slot.span, 0);
	if (
		!width ||
		width * height !== count ||
		rows.some((row) => !row.length || row.at(-1)!.col + row.at(-1)!.span !== width)
	)
		return;
	return rows;
}

export function bodyStory(doc: ProseMirrorNode, formatAcrossCells = true) {
	const paragraphs: {
		start: number;
		end: number;
		pos: number;
		editableOffsets: boolean;
	}[] = [];
	const chunks: string[] = [];
	const entries: BodyTable[] = [];
	const rowEnds = new Map<number, number>();
	let start = 0;
	const push = (s: string) => {
		chunks.push(s);
		start += s.length;
	};
	const paragraph = (node: ProseMirrorNode, pos: number, cellEnd: boolean) => {
		const text = node.textBetween(0, node.content.size, '', (leaf) =>
			leaf.type.name === 'hardBreak' ? '\v' : '\uFFFC',
		);
		paragraphs.push({
			start,
			end: start + text.length,
			pos: pos + 1,
			editableOffsets: text.length === node.content.size,
		});
		push(text);
		push(cellEnd ? mark : '\r');
	};
	const endRow = () => {
		push(mark);
		const last = paragraphs.at(-1);
		if (last) rowEnds.set(start, last.end);
	};
	const fallbackEnds = new Set<number>();
	const visit = (
		node: ProseMirrorNode,
		pos: number,
		parent: ProseMirrorNode | null,
		index: number,
	) => {
		if (node.type.name === 'tableRow') fallbackEnds.add(pos + node.nodeSize - 2);
		if (node.type.name !== 'paragraph') return true;
		const cellEnd = parent?.type.name === 'tableCell' && index === parent.childCount - 1;
		paragraph(node, pos, cellEnd);
		if (cellEnd && fallbackEnds.has(pos + node.nodeSize)) endRow();
		return false;
	};
	doc.descendants((node, pos, parent, index) => {
		if (node.type.name !== 'table' || parent !== doc) return visit(node, pos, parent, index);
		const entry: BodyTable = { start, end: start };
		entries.push(entry);
		const slots = storySlots(node);
		if (!slots) {
			// Preserve text and indexing of an unsupported table, never expose a fabricated grid.
			node.descendants((child, offset, parent, index) =>
				visit(child, pos + 1 + offset, parent, index),
			);
		} else {
			const rows: NonNullable<BodyTable['rows']> = [];
			node.forEach((_row, rowOffset, r) => {
				let cellPos = pos + rowOffset + 2;
				rows.push(
					slots[r]!.map(({ cell, span, offset }) => {
						const from = start;
						if (offset) {
							push(mark);
							return { start: from, end: start, columnSpan: span, continuation: true };
						}
						cell.forEach((p, offset, index) =>
							paragraph(p, cellPos + 1 + offset, index === cell.childCount - 1),
						);
						cellPos += cell.nodeSize;
						return {
							start: from,
							end: start,
							columnSpan: span,
							rowSpan: cell.attrs.rowspan as number,
						};
					}),
				);
				endRow();
			});
			entry.rows = rows;
		}
		entry.end = start;
		return false;
	});
	if (doc.lastChild?.type.name === 'table') chunks.push('\r');
	const text = chunks.join('') || '\r';
	// Editor positions include structural nodes. Word positions count story
	// characters, including the paragraph and end-of-cell markers.
	const convert = (offset: number, from: 'pos' | 'start') => {
		let lo = 0,
			hi = paragraphs.length;
		while (lo < hi) {
			const mid = (lo + hi) >>> 1;
			if (paragraphs[mid]![from] <= offset) lo = mid + 1;
			else hi = mid;
		}
		const paragraph = paragraphs[lo - 1];
		if (!paragraph?.editableOffsets) return;
		const delta = offset - paragraph[from];
		if (delta < 0 || delta > paragraph.end - paragraph.start) return;
		return (from === 'pos' ? paragraph.start : paragraph.pos) + delta;
	};
	const span = (from: number, to: number) => {
		const start = convert(from, 'pos');
		const end = convert(to, 'pos');
		return start === undefined || end === undefined ? undefined : { start, end };
	};
	const visibleEnd = (end: number) => rowEnds.get(end) ?? end - 2;
	const positions = (start: number, end: number) => {
		const from = convert(start, 'start');
		const to = convert(end, 'start');
		if (from === undefined || to === undefined) throw new VbaHostError(4605);
		return { from, to };
	};
	let ranges: { name: string; start: number; end: number }[] | undefined;
	const bookmarks = () =>
		(ranges ??= bookmarkRanges(doc).flatMap(({ name, from, to }) => {
			const bounds = span(from, to);
			return bounds ? [{ name, ...bounds }] : [];
		}));
	const tables = () => {
		if (entries.length > 4096) throw new VbaHostError(7);
		return entries;
	};
	// Font and paragraph commands never replace structure. The core has
	// already removed a terminal cell, row or paragraph mark. A row may
	// still end with the last cell's mark and hidden continuation marks.
	const formatPositions = (start: number, end: number) => {
		for (const table of tables()) {
			if (table.start > end) break;
			if (table.end <= start) continue;
			if (!table.rows) throw new VbaHostError(4605);
			if (
				!formatAcrossCells &&
				!table.rows.some((row) =>
					row.some((cell) => !cell.continuation && cell.start <= start && end <= cell.end - 2),
				)
			)
				throw new VbaHostError(4605);
		}
		let skipped = 0;
		while (
			end - start >= mark.length &&
			convert(end, 'start') === undefined &&
			text.endsWith(mark, end)
		) {
			if (++skipped > 4096) throw new VbaHostError(7);
			end -= mark.length;
		}
		return positions(start, end);
	};
	return { text, paragraphs, positions, formatPositions, span, bookmarks, tables, visibleEnd };
}
