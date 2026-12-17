import type { LayoutFootnoteBox, LayoutPageBox } from './result';
import type { LayoutColumns } from './input';
import { noteBottomWithTrailing, splitNote } from './footnote-split';
import {
	balancedFootnotes,
	footnoteColumns,
	minimumFootnoteHeight,
	type ReflowFootnote,
} from './footnote-columns';

/** Bottom of a note's first line or row; a note's last line brings its paragraph's space after. */
function firstLineBottom(note: LayoutFootnoteBox | undefined): number {
	const first = note?.blocks?.[0] ?? note?.paragraphs[0];
	if (!note || !first) return note?.heightPx ?? 0;
	if (first.kind === 'table')
		return noteBottomWithTrailing(note, first.yPx + (first.rows[0]?.heightPx ?? first.heightPx));
	return noteBottomWithTrailing(
		note,
		first.yPx + (first.lines[0]?.yPx ?? 0) + (first.lines[0]?.heightPx ?? first.heightPx),
	);
}

/**
 * Bottom of the lines a note can start a page with: its first line, or under widow and orphan
 * control two lines of its first paragraph, and all of a paragraph of two or three lines.
 */
function openingBottom(note: LayoutFootnoteBox | undefined): number {
	const first = note?.blocks?.[0] ?? note?.paragraphs[0];
	if (first?.kind !== 'paragraph' || !first.widowControl || first.lines.length < 2)
		return firstLineBottom(note);
	const line = first.lines[first.lines.length <= 3 ? first.lines.length - 1 : 1]!;
	return noteBottomWithTrailing(note!, first.yPx + line.yPx + line.heightPx);
}

/**
 * Bottom of the second line of a note, or of its only line: Word keeps a reference line on the
 * page only while at least two lines of its note fit below it (#423).
 */
function minimumBottom(note: LayoutFootnoteBox | undefined): number {
	const bottoms = (note?.blocks ?? note?.paragraphs ?? []).flatMap((block) =>
		block.kind === 'table'
			? block.rows.map((row) => block.yPx + row.yPx + row.heightPx)
			: block.lines.map((line) => block.yPx + line.yPx + line.heightPx),
	);
	const second = bottoms[Math.min(2, bottoms.length) - 1];
	return Math.max(
		openingBottom(note),
		note && second !== undefined ? noteBottomWithTrailing(note, second) : firstLineBottom(note),
	);
}

/** Space for the short rule above a page's footnotes. */
export const FOOTNOTE_SEPARATOR_PX = 12;

export type FootnoteReferenceKind = 'paragraph' | 'table';

/** The notes and column geometry already established on a continued physical page. */
export interface FootnotePageArea {
	columns: LayoutColumns;
	sources: readonly LayoutFootnoteBox[];
	reflows: ReadonlyMap<string, ReflowFootnote>;
}

/** Page-wide note reservation and continuation. The source document is never changed. */
export class FootnoteFlow {
	private pending:
		| {
				blockId: string;
				notes: LayoutFootnoteBox[];
				bodyMinimum: number;
				freshBodyMinimum: number;
				reference: FootnoteReferenceKind;
				referenceHeights: ReadonlyMap<string, number> | undefined;
				deferrable: boolean;
		  }
		| undefined;
	private remaining: LayoutFootnoteBox[] = [];
	private sources = new WeakMap<LayoutPageBox, LayoutFootnoteBox[]>();

	constructor(
		private readonly report: (message: string) => void,
		private readonly separator?: (
			page: LayoutPageBox,
			continued: boolean,
		) => LayoutPageBox['footnoteSeparator'],
		private readonly columns?: LayoutColumns,
		private readonly reflow: ReflowFootnote = (note) => note,
		private readonly continued?: { pageIndex: number; area: FootnotePageArea },
		private readonly laterReference?: 'oneLine' | 'canDefer',
	) {}

	columnsFor(page: LayoutPageBox): LayoutColumns | undefined {
		return this.areaOn(page)?.columns ?? this.columns;
	}

	continuedArea(page: LayoutPageBox): FootnotePageArea | undefined {
		const columns = this.columnsFor(page);
		const sources = this.sourcesOn(page);
		if (!columns || !sources.length) return undefined;
		return {
			columns,
			sources,
			reflows: new Map(sources.map(({ id }) => [id, this.reflowFor(id)])),
		};
	}

	private areaOn(page: LayoutPageBox): FootnotePageArea | undefined {
		return this.continued?.pageIndex === page.index ? this.continued.area : undefined;
	}

	private sourcesOn(page: LayoutPageBox): readonly LayoutFootnoteBox[] {
		return this.sources.get(page) ?? this.areaOn(page)?.sources ?? [];
	}

	private reflowFor(id: string): ReflowFootnote {
		return this.continued?.area.reflows.get(id) ?? this.reflow;
	}

	private readonly reflowNote: ReflowFootnote = (note, width) =>
		this.reflowFor(note.id)(note, width);

	/** The separator above the notes and the room kept under them (legacy continuation notice). */
	private separatorHeight(page: LayoutPageBox, notes = this.pending?.notes ?? []): number {
		const separator = page.footnoteSeparator ?? this.separator?.(page, !!notes[0]?.continued);
		return (separator?.heightPx ?? FOOTNOTE_SEPARATOR_PX) + (separator?.trailingPx ?? 0);
	}

	get hasContinuation(): boolean {
		return this.remaining.length > 0;
	}

	hold(
		blockId: string,
		notes: LayoutFootnoteBox[],
		bodyMinimum: number,
		freshBodyMinimum = bodyMinimum,
		reference: FootnoteReferenceKind = 'paragraph',
		referenceHeights?: ReadonlyMap<string, number>,
		deferrable = true,
	): void {
		this.pending = notes.length
			? { blockId, notes, bodyMinimum, freshBodyMinimum, reference, referenceHeights, deferrable }
			: undefined;
	}

	private balancedColumns(page: LayoutPageBox): LayoutColumns | undefined {
		const columns = this.columnsFor(page);
		// A single note column can split a paragraph's note while keeping its opening lines nearby.
		return columns && (columns.count > 1 || this.pending?.reference === 'table')
			? columns
			: undefined;
	}

	reserved(page: LayoutPageBox, _columnIndex = 0): number {
		return page.footnotes?.length
			? this.separatorHeight(page) +
					(page.footnoteHeightPx ?? page.footnotes.reduce((sum, note) => sum + note.heightPx, 0))
			: 0;
	}

	pendingHeight(page: LayoutPageBox, capacity: number, bodyUsed: number, _columnIndex = 0): number {
		if (!this.pending) return 0;
		const columns = this.balancedColumns(page);
		if (columns) {
			const height =
				minimumFootnoteHeight(
					[...this.sourcesOn(page), ...this.pending.notes],
					footnoteColumns(page, columns),
					this.reflowNote,
				) + this.separatorHeight(page);
			if (height + this.pending.freshBodyMinimum <= capacity)
				return Math.max(0, height - this.reserved(page));
			return Math.max(
				firstLineBottom(this.pending.notes[0]) +
					(page.footnotes?.length ? 0 : this.separatorHeight(page)),
				capacity - bodyUsed - this.reserved(page) - this.pending.bodyMinimum,
			);
		}
		const total = this.pending.notes.reduce((sum, note) => sum + note.heightPx, 0);
		const separator = page.footnotes?.length ? 0 : this.separatorHeight(page);
		const noteCapacity = capacity - bodyUsed - this.reserved(page);
		const available = noteCapacity - this.pending.bodyMinimum;
		// A note that fits stays whole with its reference line. One that does not fit is split at a
		// line boundary: the reference line stays while two note lines fit below it (#423).
		if (total + separator <= available) return total + separator;
		// A later paragraph only needs the start of its newer note when an earlier
		// note was fully laid out on this page. Mode 14 can defer it whole (#800).
		if (
			this.laterReference &&
			this.pending.reference === 'paragraph' &&
			this.pending.notes.length === 1 &&
			page.footnotes?.length &&
			!page.footnotes.at(-1)?.continued &&
			!this.hasContinuation
		) {
			const minimum =
				this.laterReference === 'canDefer' && this.pending.deferrable
					? 0
					: openingBottom(this.pending.notes[0]);
			return Math.max(available, minimum);
		}
		const referenceHeights = this.pending.referenceHeights;
		if (referenceHeights?.size) {
			const last = this.pending.notes.at(-1)!;
			// A later reference cannot use space reserved for an earlier note. If that
			// earlier note must split, the next reference moves with its own note.
			const earlier = total - last.heightPx + separator;
			const line = referenceHeights.get(last.id) ?? this.pending.bodyMinimum;
			const keepWhole = earlier + last.heightPx <= noteCapacity - line + 1e-6;
			return Math.max(available, earlier + (keepWhole ? last.heightPx : minimumBottom(last)));
		}
		return Math.max(minimumBottom(this.pending.notes[0]) + separator, available);
	}

	/** A later column cannot grow the page-wide note area into body content already placed. */
	blockedByEarlierColumn(page: LayoutPageBox, capacity: number, bodyBottom: number): boolean {
		if (!this.pending) return false;
		if (this.balancedColumns(page))
			return (
				bodyBottom + this.reserved(page) + this.pendingHeight(page, capacity, bodyBottom) > capacity
			);
		const total = this.pending.notes.reduce((sum, note) => sum + note.heightPx, 0);
		const needed = Math.min(total, minimumBottom(this.pending.notes[0]));
		return (
			bodyBottom +
				this.reserved(page) +
				needed +
				(page.footnotes?.length ? 0 : this.separatorHeight(page)) >
			capacity
		);
	}

	commit(blockId: string, page: LayoutPageBox, available: number, _columnIndex = 0): boolean {
		if (this.pending?.blockId !== blockId) return false;
		const notes = this.pending.notes;
		this.pending = undefined;
		this.append(page, notes, available);
		return true;
	}

	resume(page: LayoutPageBox, capacity: number, _columnIndex?: number, width?: number): void {
		const notes =
			width === undefined
				? this.remaining
				: this.remaining.map((note) => this.reflowNote(note, width));
		this.remaining = [];
		this.append(page, notes, capacity);
	}

	private append(page: LayoutPageBox, notes: LayoutFootnoteBox[], available: number): void {
		if (!page.footnotes?.length && notes.length) {
			const separator = this.separator?.(page, !!notes[0]?.continued);
			if (separator) page.footnoteSeparator = separator;
		}
		const columns = this.columnsFor(page);
		if (columns) {
			const sources = [...this.sourcesOn(page), ...notes];
			this.sources.set(page, sources);
			const geometry = footnoteColumns(page, columns);
			const previousHeight = page.footnoteHeightPx ?? 0;
			const capacity = Math.max(
				0,
				available + previousHeight - (page.footnotes?.length ? 0 : this.separatorHeight(page)),
			);
			let packed = balancedFootnotes(sources, geometry, capacity, this.reflowNote);
			if (!packed.placed.length && sources.length) {
				this.report(
					'A footnote line was taller than its available page area and was placed without splitting.',
				);
				packed = balancedFootnotes(
					sources,
					geometry,
					firstLineBottom(this.reflowNote(sources[0]!, geometry[0]!.widthPx)),
					this.reflowNote,
					false,
				);
			}
			page.footnotes = packed.placed;
			page.footnoteHeightPx = packed.heightPx;
			this.remaining = packed.remaining.map((note) => ({
				...note,
				continued: !!note.continued || packed.placed.some((fragment) => fragment.id === note.id),
			}));
			return;
		}
		let top = page.footnotes?.reduce((sum, note) => sum + note.heightPx, 0) ?? 0;
		let budget = Math.max(0, available - (page.footnotes?.length ? 0 : this.separatorHeight(page)));
		for (let index = 0; index < notes.length; index++) {
			const note = notes[index]!;
			let split = splitNote(note, budget);
			if (!split.before && !page.footnotes?.length) {
				split = splitNote(note, firstLineBottom(note), false);
				this.report(
					'A footnote line was taller than its available page area and was placed without splitting.',
				);
			}
			if (split.before) {
				(page.footnotes ??= []).push({ ...split.before, yPx: top });
				top += split.before.heightPx;
				budget -= split.before.heightPx;
			}
			if (split.after) {
				this.remaining.push(split.after, ...notes.slice(index + 1));
				break;
			}
		}
	}
}
