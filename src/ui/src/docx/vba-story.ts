import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { VbaHostError } from 'ooxml-core/vba/run';
import { bookmarkRanges } from './bookmark-commands';

interface Span {
	start: number;
	end: number;
}
interface BodyTable extends Span {
	rows?: Span[][];
}

/** Reuse the story offsets, including end-of-cell markers. Retain one
 * slot per top-level table even when its grid is too complex to address. */
function tableRanges(
	doc: ProseMirrorNode,
	paragraphs: readonly (Span & { pos: number; cellEnd: boolean; rowEnd: boolean })[],
) {
	const tables: BodyTable[] = [];
	let index = 0;
	doc.forEach((node, pos) => {
		if (node.type.name !== 'table') return;
		if (tables.length >= 4096) throw new VbaHostError(7);
		while (index < paragraphs.length && paragraphs[index]!.pos < pos) index++;
		let next = index;
		while (index < paragraphs.length && paragraphs[index]!.pos < pos + node.nodeSize) index++;
		const start = paragraphs[next]?.start ?? paragraphs.at(-1)?.end ?? 0;
		const last = index > next ? paragraphs[index - 1] : undefined;
		const end = last ? last.end + (last.rowEnd ? 4 : last.cellEnd ? 2 : 1) : start;
		const entry: BodyTable = { start, end };
		tables.push(entry);
		const width = node.firstChild?.childCount;
		if (!width || !node.attrs.structureEditable || width * node.childCount > 65_536) return;
		const rows: Span[][] = [];
		for (let r = 0; r < node.childCount; r++) {
			const row = node.child(r);
			if (row.childCount !== width) return;
			const cells: Span[] = [];
			for (let c = 0; c < width; c++) {
				const cell = row.child(c);
				if (cell.attrs.colspan !== 1 || cell.attrs.rowspan !== 1 || cell.attrs.continueKeys) return;
				const first = paragraphs[next];
				for (let i = 0; i < cell.childCount; i++) {
					if (cell.child(i).type.name !== 'paragraph') return;
					next++;
				}
				const final = paragraphs[next - 1];
				if (!first || !final?.cellEnd || next > index) return;
				cells.push({ start: first.start, end: final.end + 2 });
			}
			rows.push(cells);
		}
		if (next === index) entry.rows = rows;
	});
	return tables;
}

export function bodyStory(doc: ProseMirrorNode) {
	const paragraphs: {
		start: number;
		end: number;
		pos: number;
		editableOffsets: boolean;
		cellEnd: boolean;
		rowEnd: boolean;
	}[] = [];
	const rowEnds = new Set<number>();
	const chunks: string[] = [];
	let start = 0;
	doc.descendants((node, pos, parent, index) => {
		if (node.type.name === 'tableRow') rowEnds.add(pos + node.nodeSize - 2);
		if (node.type.name !== 'paragraph') return true;
		const text = node.textBetween(0, node.content.size, '', (leaf) =>
			leaf.type.name === 'hardBreak' ? '\v' : '\uFFFC',
		);
		const end = start + text.length;
		const cellEnd = parent?.type.name === 'tableCell' && index === parent.childCount - 1;
		const rowEnd = cellEnd && rowEnds.has(pos + node.nodeSize);
		paragraphs.push({
			start,
			end,
			pos: pos + 1,
			editableOffsets: text.length === node.content.size,
			cellEnd,
			rowEnd,
		});
		const mark = rowEnd ? '\r\u0007\r\u0007' : cellEnd ? '\r\u0007' : '\r';
		chunks.push(text, mark);
		start = end + mark.length;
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
	const visibleEnd = (end: number) => {
		const p = paragraphs.find((item) => item.rowEnd && item.end + 4 === end);
		return p?.end ?? end - 2;
	};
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
	let grid: BodyTable[] | undefined;
	const tables = () => (grid ??= tableRanges(doc, paragraphs));
	return { text, paragraphs, positions, span, bookmarks, tables, visibleEnd };
}
