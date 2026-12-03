import { SectionFlow } from './section-flow';
import { FOOTNOTE_SEPARATOR_PX } from './page-cursor';
import { balanceColumns, canBalanceBlock } from './balance-columns';
import type { TextMeasurer } from './measure';
import { withParagraphCache } from './paragraph-cache';
import type { LayoutDocumentInput, LayoutSection, StoryExclusions } from './input';
import type { LayoutPageBox, LayoutResult } from './result';
import { inFlow } from './result';
import type { Exclusion } from './wrap';
import { pageNumberValues } from './page-fields';

/**
 * Word inserts parity blanks for continued page numbering. A restart starts on the next sheet
 * regardless of the section break's parity. A blank counts towards the preceding section.
 */
function insertParityBlank(
	pages: LayoutPageBox[],
	section: LayoutSection,
	original: LayoutSection | undefined,
	input: LayoutDocumentInput,
	hasNumberRestarts: boolean,
): void {
	const previous = pages.at(-1);
	if (!previous || (section.break !== 'evenPage' && section.break !== 'oddPage')) return;
	if (section.pageNumbering?.start !== undefined) return;
	const previousNumber = hasNumberRestarts ? pageNumberValues(input, pages).at(-1) : undefined;
	const nextNumber = (previousNumber ?? pages.length) + 1;
	const wanted = section.break === 'evenPage' ? 0 : 1;
	if (nextNumber % 2 === wanted) return;
	const marginLeftPx = previous.marginLeftPx;
	const marginRightPx = previous.marginRightPx;
	const { widthPx, heightPx } = section.page;
	pages.push({
		index: pages.length,
		sectionIndex: previous.sectionIndex,
		pageInSection: previous.pageInSection + 1,
		widthPx,
		heightPx,
		marginTopPx: original?.page.marginTopPx ?? previous.marginTopPx,
		marginRightPx,
		marginBottomPx: original?.page.marginBottomPx ?? previous.marginBottomPx,
		marginLeftPx,
		columns: [{ xPx: 0, widthPx: Math.max(1, widthPx - marginLeftPx - marginRightPx), blocks: [] }],
	});
	if (input.storyMargins) Object.assign(pages.at(-1)!, input.storyMargins(pages));
}

/** Extends left/right borders and shading of grouped paragraphs across spacing between them (#583). */
function joinGroupedParagraphBorders(pages: LayoutPageBox[], section: LayoutSection): void {
	const joins = new Set(
		section.blocks.flatMap((block) =>
			block.kind === 'paragraph' && block.borderJoinNext ? [block.id] : [],
		),
	);
	if (!joins.size) return;
	for (const page of pages) {
		for (const column of page.columns) {
			const boxes = column.blocks;
			for (let index = 0; index < boxes.length; index++) {
				const box = boxes[index]!;
				if (box.kind !== 'paragraph' || !box.frame || !joins.has(box.blockId)) continue;
				const next = boxes[index + 1];
				if (
					next?.kind === 'paragraph' &&
					next.frame &&
					box.frame.leftPx === next.frame.leftPx &&
					box.frame.widthPx === next.frame.widthPx
				) {
					const nextTop = next.yPx + (next.frame.topPx ?? 0);
					const boxTop = box.yPx + (box.frame.topPx ?? 0);
					box.frame = {
						...box.frame,
						heightPx: Math.max(box.heightPx - (box.frame.topPx ?? 0), nextTop - boxTop),
					};
				}
			}
		}
	}
}

/** Shifts each page's content down for centered or bottom-aligned sections (`w:vAlign`). */
function alignVertically(
	pages: LayoutPageBox[],
	section: LayoutSection,
	note: (m: string) => void,
) {
	const align = section.verticalAlign;
	if (!align || align === 'top') return;
	if (align === 'both') {
		note('Vertically justified sections are laid out top-aligned.');
		return;
	}
	for (const page of pages) {
		const footnoteHeight = page.footnoteColumnAreas?.length
			? Math.max(
					...page.footnoteColumnAreas.map(
						(area) => area.heightPx + (area.separator?.heightPx ?? FOOTNOTE_SEPARATOR_PX),
					),
				)
			: page.footnotes?.length
				? (page.footnoteSeparator?.heightPx ?? FOOTNOTE_SEPARATOR_PX) +
					(page.footnoteHeightPx ??
						page.footnotes.reduce((sum, footnote) => sum + footnote.heightPx, 0))
				: 0;
		const available = page.heightPx - page.marginTopPx - page.marginBottomPx - footnoteHeight;
		const used = Math.max(
			0,
			...page.columns.flatMap((column) =>
				column.blocks.filter(inFlow).map((block) => block.yPx + block.heightPx),
			),
		);
		const shift = (available - used) / (align === 'center' ? 2 : 1);
		if (shift <= 0) continue;
		for (const column of page.columns) for (const block of column.blocks) block.yPx += shift;
	}
}

/** Prefix pages from a prior pass that precede the earliest changed exclusion. */
export interface SectionPrefixReuse {
	/** Pages produced by the prior pass. */
	pages: readonly LayoutPageBox[];
	/** Exclusive end page index of each section in `pages`. */
	sectionEndPages: readonly number[];
	/** Approximations emitted by each section in the prior pass. */
	sectionNotes: readonly (readonly string[])[];
	/** Earliest page index whose exclusions changed; sections ending at or before this can be reused. */
	beforePage: number;
}

/** Paginates an already-adapted engine input. See `layout.ts` for the DocumentModel-facing entry point. */
export function layoutSections(
	input: LayoutDocumentInput,
	measurer: TextMeasurer,
	exclusions?: ReadonlyMap<number, Exclusion[]>,
	storyExclusions?: StoryExclusions,
	prefixReuse?: SectionPrefixReuse,
	outSectionEndPages?: number[],
	outSectionNotes?: string[][],
	pinnedFloatingTables?: Map<string, { pageIndex: number; yPx: number }>,
): LayoutResult {
	const approximations = new Set<string>();
	const pages: LayoutPageBox[] = [];
	const exclusionsFor = (pagination: LayoutPageBox[]) =>
		exclusions || storyExclusions
			? (index: number) => {
					const body = exclusions?.get(index);
					const page = pagination[index];
					const story = page && storyExclusions?.(pagination, page);
					return story?.length ? (body?.length ? [...body, ...story] : story) : body;
				}
			: undefined;
	let previousFlow: SectionFlow | undefined;
	// Balancing lays a section out up to 17 times at one column width: measure each paragraph once.
	let balanceMeasurer: TextMeasurer | undefined;
	let canReusePrefix = Boolean(prefixReuse && prefixReuse.beforePage > 0);
	const hasNumberRestarts = input.sections.some(
		(section) => section.pageNumbering?.start !== undefined,
	);
	input.sections.forEach((section, index) => {
		const sectionNoteList: string[] = [];
		const note = (message: string) => {
			approximations.add(message);
			if (outSectionNotes && !sectionNoteList.includes(message)) sectionNoteList.push(message);
		};
		const next = input.sections[index + 1];
		if (canReusePrefix && prefixReuse) {
			const endPage = prefixReuse.sectionEndPages[index];
			if (
				endPage !== undefined &&
				endPage <= prefixReuse.beforePage &&
				next?.break !== 'continuous'
			) {
				for (let p = pages.length; p < endPage; p++) {
					const reused = prefixReuse.pages[p]!;
					// Strip prior floats array copy so positionFloats can recompute cleanly on the pass.
					if (reused.floats) {
						const { floats: _floats, ...withoutFloats } = reused;
						pages.push(withoutFloats);
					} else {
						pages.push(reused);
					}
				}
				for (const message of prefixReuse.sectionNotes[index] ?? []) note(message);
				if (outSectionEndPages) outSectionEndPages[index] = pages.length;
				if (outSectionNotes) outSectionNotes[index] = sectionNoteList;
				previousFlow = undefined;
				return;
			}
			canReusePrefix = false;
		}
		const previous = input.sections[index - 1];
		insertParityBlank(pages, section, previous, input, hasNumberRestarts);
		const first = pages.length;
		const page = pages.at(-1);
		let continueAt: number | undefined;
		const footnoteArea =
			section.break === 'continuous' &&
			page?.footnotes?.length &&
			previous?.modernFootnoteSeparator &&
			section.modernFootnoteSeparator &&
			page.marginBottomPx === section.page.marginBottomPx
				? previousFlow?.cursor.continuedFootnotes
				: undefined;
		if (
			section.break === 'continuous' &&
			previousFlow &&
			previous &&
			page &&
			page.widthPx === section.page.widthPx &&
			page.heightPx === section.page.heightPx
		) {
			if (page.footnotes?.length && !footnoteArea)
				note('Continuous sections sharing a page with footnotes start a new page.');
			else if (
				(previous.verticalAlign && previous.verticalAlign !== 'top') ||
				(section.verticalAlign && section.verticalAlign !== 'top')
			)
				note('Continuous sections with vertical alignment changes start a new page.');
			else if (
				(previous.columns?.count ?? 1) > 1 &&
				!previousFlow.balanced &&
				!previous.endsWithIgnoredColumnBreak
			)
				note(
					'Continuous breaks after multi-column sections requiring unsupported balancing start a new page; balancing those layouts (floats, legacy footnotes or explicit breaks) is not yet modeled.',
				);
			else continueAt = previousFlow.cursor.finishBand();
		}
		const wantsBalance =
			(section.columns?.count ?? 1) > 1 &&
			next?.break === 'continuous' &&
			next.page.widthPx === section.page.widthPx &&
			next.page.heightPx === section.page.heightPx &&
			(!section.verticalAlign || section.verticalAlign === 'top');
		const sectionMeasurer = wantsBalance
			? (balanceMeasurer ??= withParagraphCache(measurer))
			: measurer;
		const basePages = wantsBalance ? pages.slice() : [];
		const baseTail =
			wantsBalance && continueAt !== undefined ? structuredClone(pages.at(-1)) : undefined;
		let flow = new SectionFlow(
			section,
			pages,
			sectionMeasurer,
			note,
			index,
			exclusionsFor(pages),
			continueAt,
			undefined,
			undefined,
			input.storyMargins,
			input.oversizedCantSplitRow,
			continueAt === undefined ? undefined : footnoteArea,
			pinnedFloatingTables,
		);
		flow.run();
		const last = pages.at(-1)!;
		// The trial only changes capacity on the final page. Earlier floats and breaks
		// have already been resolved at full column height.
		const tailBlocks = wantsBalance
			? new Set(last.columns.flatMap((column) => column.blocks.map((block) => block.blockId)))
			: undefined;
		if (
			tailBlocks &&
			(!last.footnotes?.length || section.modernFootnoteSeparator) &&
			section.blocks.every((block) => !tailBlocks.has(block.id) || canBalanceBlock(block))
		) {
			// Manual column breaks, tables and notes keep the full band extent.
			const paragraphSpacing =
				!section.endsWithIgnoredColumnBreak &&
				section.blocks.every(
					(block) =>
						block.kind === 'paragraph' &&
						!block.footnotes?.length &&
						!block.runs.some((run) => run.breakAfter === 'column'),
				);
			const balancedNotes = new WeakMap<SectionFlow, string[]>();
			const balanced = balanceColumns(
				basePages,
				last.index,
				flow.cursor.physicalColumnHeightPx,
				(trialPages, heightPx) => {
					const trialNotes: string[] = [];
					const trial = new SectionFlow(
						section,
						trialPages,
						sectionMeasurer,
						(message) => trialNotes.push(message),
						index,
						exclusionsFor(trialPages),
						continueAt,
						{
							pageIndex: last.index,
							heightPx,
							...(paragraphSpacing && { paragraphSpacing: true }),
						},
						undefined,
						input.storyMargins,
						input.oversizedCantSplitRow,
						continueAt === undefined ? undefined : footnoteArea,
						pinnedFloatingTables && new Map(pinnedFloatingTables),
					);
					trial.run();
					balancedNotes.set(trial, trialNotes);
					return trial;
				},
				baseTail,
			);
			if (balanced.flow.balanceValid) {
				pages.splice(0, pages.length, ...balanced.pages);
				flow = balanced.flow;
				for (const message of balancedNotes.get(flow) ?? []) note(message);
				flow.balanced = true;
			}
		}
		previousFlow = flow;
		joinGroupedParagraphBorders(pages.slice(first), section);
		alignVertically(pages.slice(first), section, note);
		if (outSectionEndPages) outSectionEndPages[index] = pages.length;
		if (outSectionNotes) outSectionNotes[index] = sectionNoteList;
	});
	return { pages, approximations: [...approximations] };
}
