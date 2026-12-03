import type { LayoutTableCell, LayoutTableRow } from './input';
import type { LayoutParagraphBox, LayoutTableRowBox } from './result';
import { cellContentBottom } from './table-content';
import type { RowLayout } from './table-layout';
import { splitCellAtHeight } from './table-row-split';

interface Span {
	cells: number[];
}

interface Story extends Span {
	start: number;
	source: LayoutTableCell;
	boxes: LayoutParagraphBox[];
	top: number;
	bottom: number;
	trailing: number;
	shading: string | undefined;
	anchor?: { row: LayoutTableRowBox; cell: number };
}

function emptyContinuation(cell: LayoutTableCell) {
	return (
		cell.verticalMerge === 'continue' &&
		!cell.blocks?.some((block) => block.kind === 'table') &&
		cell.paragraphs.every((p) => p.runs.every((run) => !run.text && !run.object))
	);
}

/** Keeps long merged stories flowing in parallel with their neighboring rows. */
export class MergedTableStories {
	private readonly starts = new Map<LayoutTableRow, Span[]>();
	private readonly active = new Set<Story>();
	private readonly started = new Set<number>();
	private readonly ended = new Map<number, Map<number, LayoutTableCell>>();

	plan(source: LayoutTableRow, rows: LayoutTableRow[]): boolean {
		const spans: Span[] = [];
		for (const [first, cell] of source.cells.entries()) {
			const span = cell.rowSpan ?? 1;
			if (span < 2) continue;
			if (
				cell.textRotation ||
				(cell.verticalAlign && cell.verticalAlign !== 'top') ||
				cell.blocks?.some((block) => block.kind === 'table') ||
				cell.paragraphs.some((p) => p.footnotes?.length || p.floats?.length || p.keepLines) ||
				span > rows.length
			)
				return false;
			const cells = [first];
			for (const row of rows.slice(1, span)) {
				const at =
					cell.xPx === undefined
						? first
						: row.cells.findIndex((part) => part.xPx === cell.xPx && part.widthPx === cell.widthPx);
				const part = row.cells[at];
				if (!part || !emptyContinuation(part) || row.isHeader || row.heightRule === 'exact')
					return false;
				cells.push(at);
			}
			spans.push({ cells });
		}
		if (!spans.length || source.isHeader || source.heightRule === 'exact') return false;
		this.starts.set(source, spans);
		return true;
	}

	/**
	 * A merge whose last row fits here can use all the space since its anchor. If that row
	 * splits, the ordinary cell splitter carries the tail with the rest of the last row.
	 */
	candidate(index: number, source: LayoutTableRow, layout: RowLayout, y: number): RowLayout {
		const starts = this.starts.get(source);
		if (!starts && !this.active.size) return layout;
		const ending = [...this.active].filter(
			(story) => index === story.start + story.cells.length - 1,
		);
		if (!starts && !ending.length) return layout;
		const cells = [...layout.cells];
		const padding = [...(layout.cellPadding ?? [])];
		const trailing = [...(layout.trailingPx ?? [])];
		let heightPx = layout.heightPx;
		for (const span of starts ?? []) cells[span.cells[0]!] = [];
		for (const story of ending) {
			const at = story.cells.at(-1)!;
			const offset = story.anchor ? story.anchor.row.yPx - y : 0;
			cells[at] = story.boxes.map((box) => ({ ...box, yPx: box.yPx + offset }));
			const bottom = padding[at]?.bottom ?? 0;
			padding[at] = { top: story.top, bottom };
			trailing[at] = story.trailing;
			heightPx = Math.max(heightPx, cellContentBottom(cells[at], bottom) + story.trailing);
		}
		return { ...layout, cells, cellPadding: padding, trailingPx: trailing, heightPx };
	}

	place(index: number, source: LayoutTableRow, initial: RowLayout, row: LayoutTableRowBox): void {
		const starts = this.starts.get(source);
		if (starts && !this.started.has(index)) {
			this.started.add(index);
			for (const span of starts) {
				const at = span.cells[0]!;
				const padding = initial.cellPadding?.[at];
				this.active.add({
					...span,
					start: index,
					source: source.cells[at]!,
					boxes: initial.cells[at] ?? [],
					top: padding?.top ?? 0,
					bottom: padding?.bottom ?? 0,
					trailing: initial.trailingPx?.[at] ?? 0,
					shading: initial.geometry[at]?.shading,
				});
			}
		}
		for (const story of this.active) {
			const cell = story.cells[index - story.start];
			if (cell === undefined) continue;
			const geometry = row.geometry?.[cell];
			const remainingRows = story.start + story.cells.length - index;
			if (row.geometry && geometry && ((!story.anchor && remainingRows > 1) || story.shading))
				row.geometry[cell] = {
					...geometry,
					...(!story.anchor && remainingRows > 1 ? { mergeRows: remainingRows } : {}),
					...(story.shading && !geometry.shading ? { shading: story.shading } : {}),
				};
			story.anchor ??= { row, cell };
			if (index !== story.start + story.cells.length - 1) continue;
			const anchor = story.anchor;
			if (anchor.row !== row) {
				anchor.row.cells[anchor.cell] = (row.cells[cell] ?? []).map((box) => ({
					...box,
					yPx: box.yPx + row.yPx - anchor.row.yPx,
				}));
				row.cells[cell] = [];
			}
			this.active.delete(story);
			const ended = this.ended.get(index) ?? new Map();
			ended.set(cell, story.source);
			this.ended.set(index, ended);
		}
	}

	/** Reflowing the split last row still needs the merged text from its restart cell. */
	continuation(index: number, row: LayoutTableRow): LayoutTableRow {
		const ended = this.ended.get(index);
		if (!ended) return row;
		return {
			...row,
			cells: row.cells.map((cell, at) => {
				const source = ended.get(at);
				if (!source) return cell;
				const { blocks: _emptyBlocks, ...frame } = cell;
				return {
					...frame,
					paragraphs: source.paragraphs,
					...(source.blocks ? { blocks: source.blocks } : {}),
				};
			}),
		};
	}

	finishFragment(available: number, height: number, last: LayoutTableRowBox | undefined): number {
		if (!last) return height;
		let bottom = height;
		for (const story of this.active) {
			const { anchor } = story;
			if (!anchor) continue;
			const { row, cell } = anchor;
			const split = splitCellAtHeight(story.boxes, available - row.yPx - story.bottom + 1e-6);
			row.cells[cell] = split.before;
			if (split.before.length)
				bottom = Math.max(bottom, row.yPx + split.beforeHeightPx + story.bottom);
			story.boxes = split.after.map((box) => ({ ...box, yPx: box.yPx + story.top }));
			delete story.anchor;
		}
		last.heightPx += bottom - height;
		return bottom;
	}
}
