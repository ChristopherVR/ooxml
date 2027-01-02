import type { LayoutColumns, LayoutPageGeometry, StoryMargins } from './input';
import { footnoteColumns, type ReflowFootnote } from './footnote-columns';
import { expectDefined } from '../expect-defined';
import { FootnoteFlow, type FootnotePageArea, type FootnoteReferenceKind } from './footnote-flow';
import { LegacyFootnoteFlow } from './legacy-footnote-flow';
export { FOOTNOTE_SEPARATOR_PX } from './footnote-flow';
import type { LayoutBlockBox, LayoutColumnBox, LayoutFootnoteBox, LayoutPageBox } from './result';
import { inFlow } from './result';
import { balancedParagraphBottom, type ColumnBalance } from './balance-columns';

/** Columns left empty in a row, each with more room than the one before, until content stays. */
const MAX_EMPTY_COLUMNS = 8;

/**
 * Mutable fill-position bookkeeping for one section: which page/column is
 * currently being filled and how much vertical space remains in it. A new
 * `PageCursor` is created per section. Compatible continuous sections reuse
 * the last physical page, with their own column band and future page geometry.
 */
export class PageCursor {
	readonly pages: LayoutPageBox[];
	private readonly equalColumnWidthPx: number;
	private activeColumns: LayoutColumnBox[] = [];
	private columnTopPx = 0;
	private geometry: LayoutPageGeometry;
	private columns: LayoutColumns;
	private columnIndex = 0;
	private yPx = 0;
	private readonly sectionIndex: number;
	private pageInSection = 0;
	/** Floating tables (by id) that pushed an earlier in-flow table below them, with that page. */
	readonly tablesPushedByFloat = new Map<string, number>();
	private readonly footnotes: FootnoteFlow | LegacyFootnoteFlow;
	/** Whether this column took a line, a whole row or a part of a note. */
	private progressed = true;
	private emptyColumns = 0;

	constructor(
		pages: LayoutPageBox[],
		geometry: LayoutPageGeometry,
		columns: LayoutColumns,
		sectionIndex = 0,
		continueAt?: number,
		private balance?: ColumnBalance,
		report: (message: string) => void = () => {},
		separator?: (page: LayoutPageBox, continued: boolean) => LayoutPageBox['footnoteSeparator'],
		noteColumns?: LayoutColumns,
		reflow?: ReflowFootnote,
		private readonly legacyFootnoteColumns = false,
		pageInSectionStart = 0,
		private readonly storyMargins?: StoryMargins,
		footnoteArea?: FootnotePageArea,
		laterFootnoteReference?: 'oneLine' | 'canDefer',
	) {
		this.footnotes = legacyFootnoteColumns
			? new LegacyFootnoteFlow(
					report,
					separator,
					reflow,
					columns.count === 1 && laterFootnoteReference === 'canDefer',
				)
			: new FootnoteFlow(
					report,
					separator,
					noteColumns,
					reflow,
					footnoteArea && {
						pageIndex: expectDefined(pages.at(-1), 'continued footnote page').index,
						area: footnoteArea,
					},
					columns.count === 1 ? laterFootnoteReference : undefined,
				);
		this.sectionIndex = sectionIndex;
		this.pageInSection = pageInSectionStart;
		this.pages = pages;
		this.geometry = geometry;
		this.columns = columns;
		const contentWidth = geometry.widthPx - geometry.marginLeftPx - geometry.marginRightPx;
		this.equalColumnWidthPx = Math.max(
			1,
			(contentWidth - columns.gapPx * (columns.count - 1)) / columns.count,
		);
		const tail = pages.at(-1);
		// A terminal page break can leave an empty continuation page. Word starts the next
		// continuous section at its top and uses that section's first-page stories.
		if (
			continueAt === 0 &&
			tail &&
			tail.pageInSection > 0 &&
			!tail.floats?.length &&
			!tail.footnotes?.length &&
			tail.columns.every((column) => !column.blocks.length)
		) {
			pages.pop();
			continueAt = undefined;
		}
		if (continueAt === undefined) this.pushPage();
		else {
			this.columnTopPx = continueAt;
			this.yPx = continueAt;
			this.activeColumns = this.columnBoxes(geometry.marginLeftPx - this.page.marginLeftPx);
			for (const column of this.activeColumns) {
				column.sectionIndex = sectionIndex;
				column.startYPx = continueAt;
				column.separator = columns.separator ?? false;
			}
			this.page.columns.push(...this.activeColumns);
		}
	}

	private columnBoxes(offsetPx = 0): LayoutColumnBox[] {
		const columnBoxes: LayoutColumnBox[] = [];
		let xPx = offsetPx;
		for (let i = 0; i < this.columns.count; i++) {
			const explicit = this.columns.widths?.[i];
			const widthPx = Math.max(1, explicit?.widthPx ?? this.equalColumnWidthPx);
			columnBoxes.push({
				xPx,
				widthPx,
				blocks: [],
			});
			xPx += widthPx + (explicit?.gapPx ?? this.columns.gapPx);
		}
		return columnBoxes;
	}

	private pushPage() {
		this.geometry.beforePage?.(this.pages.length + 1);
		if (
			this.columnTopPx > 0 &&
			this.activeColumns.length > 0 &&
			this.activeColumns.every((column) => column.blocks.length === 0)
		) {
			const tail = this.pages.at(-1);
			if (tail) {
				const count = this.activeColumns.length;
				if (tail.columns.slice(-count).every((col, i) => col === this.activeColumns[i])) {
					tail.columns.splice(tail.columns.length - count, count);
				}
			}
		}
		const columnBoxes = this.columnBoxes();
		this.activeColumns = columnBoxes;
		const drawingSizePage =
			this.geometry.drawingSizePage ?? (this.storyMargins ? this.geometry : undefined);
		this.pages.push({
			index: this.pages.length,
			sectionIndex: this.sectionIndex,
			pageInSection: this.pageInSection++,
			widthPx: this.geometry.widthPx,
			heightPx: this.geometry.heightPx,
			marginTopPx: this.geometry.marginTopPx,
			marginRightPx: this.geometry.marginRightPx,
			marginBottomPx: this.geometry.marginBottomPx,
			marginLeftPx: this.geometry.marginLeftPx,
			...(drawingSizePage ? { drawingSizePage } : {}),
			columns: columnBoxes,
			...(this.columns.separator ? { columnSeparator: true } : {}),
		});
		if (this.storyMargins) Object.assign(this.page, this.storyMargins(this.pages));
		this.columnIndex = 0;
		this.columnTopPx = 0;
		this.yPx = 0;
		this.startColumn();
		this.footnotes.resume(this.page, this.physicalColumnHeightPx);
	}

	/** Counts the column left behind; the rest of a note always fills a part of the next one. */
	private startColumn() {
		this.emptyColumns = this.progressed ? 0 : this.emptyColumns + 1;
		this.progressed = this.footnotes.hasContinuation;
	}
	/** Whether nothing stayed in the column before this one. */
	get followsEmptyColumn(): boolean {
		return this.emptyColumns > 0;
	}
	/**
	 * Moving on has not helped for several columns: what comes next stays in this one, whatever its
	 * height. Every path that moves content on asks this, so a document has no more pages than its
	 * content can fill.
	 */
	get mustPlace(): boolean {
		return this.emptyColumns >= MAX_EMPTY_COLUMNS;
	}

	get page(): LayoutPageBox {
		return this.pages.at(-1)!;
	}
	get column(): LayoutColumnBox {
		return expectDefined(this.activeColumns[this.columnIndex], 'current page column');
	}
	private get noteColumnIndex(): number {
		return this.legacyFootnoteColumns ? this.page.columns.indexOf(this.column) : this.columnIndex;
	}
	get columnWidthPx(): number {
		return this.column.widthPx;
	}
	/** Reject trials that overflow an earlier column, including a kept table row. */
	get columnContentFits(): boolean {
		return this.activeColumns.every((column) =>
			column.blocks
				.filter(inFlow)
				.every((block) => block.yPx + block.heightPx <= this.columnTopPx + this.columnHeightPx),
		);
	}
	endBalance(): void {
		this.balance = undefined;
	}
	private get noteColumns(): LayoutColumns | undefined {
		return this.footnotes instanceof FootnoteFlow
			? this.footnotes.columnsFor(this.page)
			: undefined;
	}
	get continuedFootnotes(): FootnotePageArea | undefined {
		return this.footnotes instanceof FootnoteFlow
			? this.footnotes.continuedArea(this.page)
			: undefined;
	}
	get footnoteWidthPx(): number {
		const columns = this.noteColumns;
		return columns ? footnoteColumns(this.page, columns)[0]!.widthPx : this.columnWidthPx;
	}
	get y(): number {
		return this.yPx;
	}
	/** Advances the cursor down to `yPx` within the current column if it is currently above it (#595). */
	advanceTo(yPx: number): void {
		if (yPx > this.yPx) this.yPx = yPx;
	}
	/** Starts a relocated floating table above the body margin of a fresh page. */
	beginAboveMargin(offsetPx: number): void {
		if (this.atColumnTop) this.yPx = Math.min(this.yPx, offsetPx);
	}
	get usedColumnHeightPx(): number {
		return this.yPx - this.columnTopPx;
	}
	/**
	 * At the top of a later page or a later column of the section (not the section's first page, nor
	 * a continuous band). Word drops the space before of the paragraph placed here, whether a page
	 * break, a natural overflow, `pageBreakBefore` or a column overflow brought it (spacing-probe.json).
	 */
	get atContinuationTop(): boolean {
		return (
			this.atColumnTop &&
			this.columnTopPx === 0 &&
			(this.page.pageInSection > 0 || this.columnIndex > 0)
		);
	}
	get atColumnTop(): boolean {
		return this.yPx <= this.columnTopPx;
	}
	/** True when this column band starts partway down a page below an earlier continuous section. */
	get hasPrecedingBand(): boolean {
		return this.columnTopPx > 0;
	}
	get hasPageContent(): boolean {
		return this.page.columns.some((column) => column.blocks.length > 0);
	}
	get columnHeightPx(): number {
		const height = this.physicalColumnHeightPx;
		return this.balance?.pageIndex === this.page.index
			? Math.min(height, this.balance.heightPx)
			: height;
	}
	/**
	 * Notes print below this column's body. A paragraph's space after may run past the bottom margin;
	 * in mode 15 it may not run into the separator above the notes (R-apres-sur-notes, #1095).
	 */
	get notesBelowBody(): boolean {
		return (
			this.footnotes.reserved(this.page, this.noteColumnIndex) > 0 || this.pendingHeightPx() > 0
		);
	}
	/** Only physical column bottoms permit space below the final baseline to run past the limit. */
	get allowsLineSpacingOverhang(): boolean {
		return (
			this.balance?.pageIndex !== this.page.index ||
			this.balance.heightPx >= this.physicalColumnHeightPx
		);
	}
	get physicalColumnHeightPx(): number {
		const nominalBottom = this.geometry.marginBottomPx;
		// A continuous band shares the bottom of the physical page, which keeps the margin and footer
		// of the section that opened it: 01 and M-01 run their two-column band past its own 2410 tw
		// bottom margin down to the first section's footer (Word 16). A negative margin of the band
		// still allows it to overlap the footer.
		const bottom =
			this.page.sectionIndex === this.sectionIndex || nominalBottom >= 0
				? this.page.marginBottomPx
				: -nominalBottom;
		const pageHeight = this.page.heightPx - this.page.marginTopPx - bottom;
		const own = this.columns.widths?.[this.columnIndex]?.heightPx;
		return Math.max(
			this.columnTopPx > 0 ? 0 : 1,
			Math.min(pageHeight, own ?? pageHeight) - this.columnTopPx,
		);
	}
	/** Number of independently balanced note columns, distinct from legacy body-column notes. */
	get footnoteColumnCount(): number {
		return this.legacyFootnoteColumns ? 1 : (this.noteColumns?.count ?? 1);
	}
	remainingHeightPx(): number {
		// Balancing limits the body band. Its notes still reserve the bottom of the physical page.
		const used = this.usedColumnHeightPx;
		const available =
			this.physicalColumnHeightPx -
			used -
			this.footnotes.reserved(this.page, this.noteColumnIndex) -
			this.pendingHeightPx();
		return Math.min(this.columnHeightPx - used, available);
	}

	/** Close this section's column band before another section shares its page. */
	finishBand(): number {
		const balancedBottom = this.balance?.paragraphSpacing
			? balancedParagraphBottom(this.activeColumns)
			: undefined;
		const bottom =
			balancedBottom ??
			Math.max(
				this.yPx,
				...this.activeColumns.flatMap((column) =>
					column.blocks.filter(inFlow).map((block) => block.yPx + block.heightPx),
				),
			);
		for (const column of this.activeColumns) {
			column.sectionIndex = this.sectionIndex;
			column.startYPx ??= this.columnTopPx;
			column.endYPx = bottom;
			column.separator = this.columns.separator ?? false;
		}
		return bottom;
	}

	private pendingHeightPx(): number {
		return this.footnotes.pendingHeight(
			this.page,
			this.physicalColumnHeightPx,
			this.usedColumnHeightPx,
			this.noteColumnIndex,
		);
	}

	/**
	 * Reserves room for a paragraph's footnotes on whichever page its first box is placed, so the
	 * notes print on the same page as their reference, as Word does.
	 */
	holdFootnotes(
		blockId: string,
		notes: LayoutFootnoteBox[],
		bodyMinimum = 0,
		freshBodyMinimum = bodyMinimum,
		reference: FootnoteReferenceKind = 'paragraph',
		referenceHeights?: ReadonlyMap<string, number>,
		deferrable?: boolean,
	): void {
		this.footnotes.hold(
			blockId,
			notes,
			bodyMinimum,
			freshBodyMinimum,
			reference,
			referenceHeights,
			deferrable,
		);
	}

	/** Finish long notes even when the section has no more body paragraphs. */
	finishFootnotes(): void {
		while (this.footnotes.hasContinuation) {
			if (this.legacyFootnoteColumns) this.newColumn();
			else this.newPage();
		}
	}

	/** Continued notes can occupy an otherwise empty page, before body/table content starts. */
	advancePastFootnotes(minimumBodyHeight: number): void {
		while (
			(this.page.footnotes?.length &&
				this.atColumnTop &&
				this.remainingHeightPx() < minimumBodyHeight - 1e-6) ||
			(this.columnIndex > 0 &&
				this.footnotes.blockedByEarlierColumn(
					this.page,
					this.physicalColumnHeightPx,
					Math.max(
						0,
						...this.activeColumns
							.slice(0, this.columnIndex)
							.flatMap((column) =>
								column.blocks
									.filter(inFlow)
									.map((block) => block.yPx + block.heightPx - this.columnTopPx),
							),
					),
				))
		)
			if (this.legacyFootnoteColumns) this.newColumn();
			else this.newPage();
	}

	newPage(): void {
		this.pushPage();
	}
	/** Advances to the next column, or a new page when the section has no more columns. */
	newColumn(): void {
		if (this.columnIndex + 1 < this.columns.count) {
			this.columnIndex++;
			this.yPx = this.columnTopPx;
			this.startColumn();
			if (this.legacyFootnoteColumns)
				this.footnotes.resume(this.page, this.physicalColumnHeightPx, this.noteColumnIndex);
		} else {
			this.pushPage();
		}
	}

	/**
	 * Places a box at the current fill position (sets its `yPx`) and advances by `advancePx`. The box
	 * sits `offsetPx` below the fill position when the advance starts with space above it.
	 * `progress` is false for a part that shows nothing of its source yet.
	 */
	place(box: LayoutBlockBox, advancePx: number, offsetPx = 0, progress = true): void {
		this.progressed ||= progress;
		if (
			this.page.sectionIndex !== this.sectionIndex &&
			!this.page.sectionIndices?.includes(this.sectionIndex)
		) {
			(this.page.sectionIndices ??= [this.page.sectionIndex]).push(this.sectionIndex);
			this.pageInSection = 1;
		}
		box.yPx = this.yPx + offsetPx;
		this.column.blocks.push(box);
		this.yPx += advancePx;
		const bodyBottom = this.legacyFootnoteColumns
			? this.yPx
			: Math.max(
					this.yPx,
					...this.activeColumns.flatMap((column) =>
						column.blocks.filter(inFlow).map((block) => block.yPx + block.heightPx),
					),
				);
		this.footnotes.commit(
			box.blockId,
			this.page,
			this.physicalColumnHeightPx -
				(bodyBottom - this.columnTopPx) -
				this.footnotes.reserved(this.page, this.noteColumnIndex),
			this.noteColumnIndex,
		);
	}
}
