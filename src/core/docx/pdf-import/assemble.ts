/**
 * Puts each page's paragraphs, tables and pictures in reading order (`flow.ts`), joins a paragraph
 * or a table that a page break cut, and lays the pages out as sections: one per run of pages with
 * the same size, and a continuous one wherever the column layout changes.
 */
import { pageFlow, itemBottom, itemTop, type ColumnLayout, type FlowItem } from './flow';
import type { Line } from './lines';
import type { PictureBlock, SectionLayout } from './package';
import {
	continuesOnNextPage,
	RIGHT_MARGIN_CUSHION,
	type ParagraphBlock,
	type TextArea,
} from './paragraphs';
import { BAND, type RepeatedStory } from './stories';
import { joinTables, type TableBlock } from './tables';

export interface AssemblePage {
	width: number;
	height: number;
	lines: Line[];
	pictures: (PictureBlock & { x: number })[];
	tables?: TableBlock[];
	/** The bottom of the footnotes taken off the page, which still take room above the margin. */
	notesBottom?: number;
}

/** Points by which the later pages' text must start lower than page 1's to keep its own top. */
const LATER_TOP_STEP = 6;

function sectionFor(
	pages: AssemblePage[],
	area: TextArea,
	repeated: RepeatedStory[],
	start: number,
): SectionLayout {
	const page = pages[0]!;
	// Text lines and table frames (whose text left the lines) bound the text area.
	const boxes = pages.flatMap((item) => [...item.lines, ...(item.tables ?? [])]);
	const clamp = (value: number, max: number) => Math.min(max, Math.max(18, value));
	const header = repeated.find((story) => story.kind === 'header');
	const footer = repeated.find((story) => story.kind === 'footer');
	const top = clamp(
		boxes.length ? Math.min(...boxes.map((box) => box.top)) - 2 : 72,
		page.height / 3,
	);
	// When the text of every later page starts lower than page 1's, Word had a different first page
	// and a taller header on the others (#696). With no header story to carry that, the later pages
	// keep their own top through a spacer header (`laterPagesHeader`).
	// A page holding only its foot (a page number left in the body, #736) says nothing of the top.
	const laterBoxes = pages.slice(1).flatMap((item) => {
		const itemBoxes = [...item.lines, ...(item.tables ?? [])];
		return itemBoxes.every((box) => box.top > item.height * (1 - BAND)) ? [] : itemBoxes;
	});
	const laterTop =
		header || !laterBoxes.length
			? top
			: clamp(Math.min(...laterBoxes.map((box) => box.top)) - 2, page.height / 3);
	const later = laterTop > top + LATER_TOP_STEP;
	const measuredBottom = clamp(
		boxes.length
			? page.height -
					Math.max(
						...boxes.map((box) => box.bottom),
						...pages.map((item) => item.notesBottom ?? 0),
					) -
					2
			: 72,
		page.height / 3,
	);
	// On a single-page PDF the text stops wherever the document ends, not at the bottom margin.
	// Its footer, though, is where the page really ends: the text may run down to it, as in the
	// source, instead of overflowing to a second page at the first point of drift. So does a
	// footer of the later pages, taken off the one page that shows it (#736).
	const footerTop = Math.min(
		...(footer?.lines ?? []).map((line) => line.top),
		...(footer?.pictures ?? [])
			.filter((pic) => !pic.anchor?.behindDoc)
			.map((pic) => pic.anchor?.y ?? pic.top),
	);
	const footerRoom = Number.isFinite(footerTop) ? page.height + 2 - footerTop : Infinity;
	const bottom =
		pages.length === 1 || footer?.laterPages
			? Math.max(18, Math.min(top, measuredBottom, footerRoom))
			: measuredBottom;
	const titlePage = repeated.some((story) => story.laterPages);
	return {
		width: page.width,
		height: page.height,
		margins: {
			top,
			bottom,
			left: clamp(area.left, page.width / 3),
			right: clamp(page.width - area.right - RIGHT_MARGIN_CUSHION, page.width / 3),
		},
		header: header ? Math.max(12, header.distance) : later ? Math.min(36, laterTop / 2) : 36,
		footer: footer ? Math.max(12, footer.distance) : 36,
		start,
		...(later ? { laterTop } : {}),
		...(titlePage ? { titlePage } : {}),
	};
}

const layoutKey = (layout: ColumnLayout | undefined) =>
	layout ? `${layout.count}/${Math.round(layout.space)}/${layout.widths?.join(',') ?? ''}` : '1';

function withLayout(section: SectionLayout, layout: ColumnLayout | undefined): SectionLayout {
	const { columns: _columns, ...rest } = section;
	return layout ? { ...rest, columns: layout } : rest;
}

function pageContentBottom(page: AssemblePage): number {
	return Math.max(
		0,
		...page.lines.map((line) => line.bottom),
		...(page.tables ?? []).map((table) => table.bottom),
		...page.pictures.map((pic) => pic.top + pic.height),
		page.notesBottom ?? 0,
	);
}

/**
 * Whether `prevPage` stopped well above the bottom of the text area while `first` starts near the
 * top of the next page and would easily have fitted on `prevPage` (#608).
 */
function pageEndedEarly(
	prevPage: AssemblePage,
	first: FlowItem,
	section: SectionLayout,
	bodySize: number,
): boolean {
	const prevBottom = pageContentBottom(prevPage);
	if (prevBottom <= 0) return false;
	const expectedBottom = prevPage.height - Math.min(section.margins.bottom, section.margins.top);
	const textHeight = expectedBottom - section.margins.top;
	if (textHeight <= 0) return false;
	const remaining = expectedBottom - prevBottom;
	// A page whose text starts in its foot holds nothing else (a page number shown from page 2 on,
	// left in the body): it starts there only after a page break, however low it sits (#736).
	const footOnly = itemTop(first) > prevPage.height * (1 - BAND);
	if (!footOnly && itemTop(first) > section.margins.top + textHeight * 0.25) return false;
	if (first.kind === 'paragraph') {
		// Word splits a paragraph once two of its lines fit (widow control), so a page that left
		// room for its first two lines and a margin of error broke there on purpose: a page break,
		// or a heading kept with what follows it.
		// The room is measured to the lowest text of the pages (the section's bottom margin).
		const lines = first.lines;
		const needed = (lines[Math.min(1, lines.length - 1)]!.bottom - lines[0]!.top) * 1.1;
		const room = prevPage.height - section.margins.bottom - prevBottom;
		return room > 4 * bodySize && room > needed + 2 * bodySize;
	}
	const needed =
		first.kind === 'picture'
			? first.height
			: Math.min(itemBottom(first) - itemTop(first), 4 * bodySize);
	return remaining > Math.max(textHeight * 0.18, 6 * bodySize) && remaining > needed + 2 * bodySize;
}

/**
 * The room above the first line of a page that ended early, to keep as space before (#737). Word
 * starts the page at its top margin, so text lower down sits under something the PDF does not
 * draw: blank paragraphs, a taller first-page header, a space before shown after the break. Word
 * keeps a space before under `w:pageBreakBefore` in the compatibility mode the package is written
 * in (14), though not at a natural page break. The part the paragraph's own line height explains
 * is left out. The room is kept only when it and
 * the paragraph's first lines would have fitted on the previous page: otherwise that page may
 * have ended for want of room, the space above coming from the flow (a blank paragraph that did
 * not fit), and keeping it would push the drift of the pages before onto another page. Nor is it
 * kept when it would push the page's own text more than a line past the bottom margin (a full
 * page that starts lower): its last lines would go onto a page of their own, a page longer for a
 * page that only started a little high.
 */
function roomAbove(
	prevPage: AssemblePage,
	page: AssemblePage,
	first: ParagraphBlock,
	section: SectionLayout,
	bodySize: number,
): number {
	const line = first.lines[0]!;
	// Line tops are measured to the glyphs: a taller line pitch than the body's puts them lower.
	const leading = (size: number, pitch: number) => pitch - 1.05 * size;
	const pitch = first.exactLineSpacing ?? line.size * 1.2 * first.lineSpacing;
	const own = Math.max(0, leading(line.size, pitch) - leading(bodySize, bodySize * 1.2));
	// The section's top margin sits 2 points above the highest text (`sectionFor`).
	const above = itemTop(first) - (section.laterTop ?? section.margins.top) - 2 - own;
	if (above < bodySize) return 0;
	const lines = first.lines;
	const needed = (lines[Math.min(1, lines.length - 1)]!.bottom - line.top) * 1.1;
	const room = prevPage.height - section.margins.bottom - pageContentBottom(prevPage);
	const spare = page.height - section.margins.bottom - pageContentBottom(page);
	return room > above + needed + bodySize && above <= spare + bodySize * 1.2 ? above : 0;
}

export function assemble(
	pages: AssemblePage[],
	area: TextArea,
	bodySize: number,
	repeated: RepeatedStory[],
): { blocks: FlowItem[]; sections: SectionLayout[]; trailingBlankPages: number } {
	const blocks: FlowItem[] = [];
	// Pages without any body content (blank pages, or only a header and a footer) in a row.
	let blankRun = 0;
	const sections: SectionLayout[] = [];
	const textWidth = area.right - area.left;
	const sizeOf = (page: AssemblePage) => `${Math.round(page.width)}x${Math.round(page.height)}`;
	let currentLayout: ColumnLayout | undefined;
	pages.forEach((page, index) => {
		for (const picture of page.pictures) {
			if (picture.width > textWidth) {
				picture.height *= textWidth / picture.width;
				picture.width = textWidth;
			}
			const before = picture.x - area.left;
			const after = area.right - (picture.x + picture.width);
			picture.align =
				before > 6 && Math.abs(before - after) < 8
					? 'center'
					: before > 6 && after < 6
						? 'right'
						: 'left';
		}
		const { items, layouts } = pageFlow(page, area, bodySize);
		const prevPage = index > 0 ? pages[index - 1] : undefined;
		const sameSize = !!prevPage && sizeOf(prevPage) === sizeOf(page);
		if (!items.length && sameSize && blocks.length) {
			// Word only makes such a page from a page break: keep it as one.
			blankRun++;
			return;
		}
		// Space around pictures and tables comes from where they sit, since paragraphs measure only text.
		items.forEach((item, at) => {
			const previous = items[at - 1];
			if (!previous || (item.kind === 'paragraph' && previous.kind === 'paragraph')) return;
			if (item.kind === 'table') return;
			const gap = Math.max(0, itemTop(item) - itemBottom(previous) - 2);
			item.spaceBefore = gap < 2 ? 0 : gap;
		});
		// A paragraph or a table cut by the page break goes on as one, unless the previous page ended early.
		const last = blocks[blocks.length - 1];
		const first = items[0];
		const activeSection = sections[sections.length - 1];
		const blankBefore = first ? blankRun : 0;
		if (first) blankRun = 0;
		const endedEarly =
			blankBefore > 0 ||
			(sameSize &&
				!!first &&
				!!activeSection &&
				pageEndedEarly(prevPage, first, activeSection, bodySize));
		const sameLayout = layoutKey(currentLayout) === layoutKey(layouts[0]);
		if (last && first && sameLayout && !endedEarly) {
			let joined = false;
			if (
				last.kind === 'paragraph' &&
				first.kind === 'paragraph' &&
				continuesOnNextPage(last, first)
			) {
				const tail = last.fragments[last.fragments.length - 1];
				if (tail) {
					const hyphen =
						/[-\u00ad]$/.test(tail.text) && /^\s*[a-z\u00df-\u00ff]/.test(first.lines[0]!.text);
					tail.text = hyphen ? tail.text.replace(/[-\u00ad]$/, '') : `${tail.text} `;
				}
				last.fragments.push(...first.fragments);
				last.lines.push(...first.lines);
				joined = true;
			} else if (last.kind === 'table' && first.kind === 'table') joined = joinTables(last, first);
			if (joined) {
				items.shift();
				layouts.shift();
			}
		} else if (endedEarly && first) {
			if (blankBefore) first.blankPagesBefore = blankBefore;
			if (first.kind === 'paragraph' || first.kind === 'picture') first.pageBreakBefore = true;
			else {
				const cellPara = first.cells[0]?.blocks[0];
				if (cellPara) cellPara.pageBreakBefore = true;
			}
			if (first.kind === 'paragraph' && prevPage && activeSection) {
				const above = roomAbove(prevPage, page, first, activeSection, bodySize);
				if (above) first.spaceBefore = Math.max(first.spaceBefore, above);
			}
		}
		if (index === 0 || sizeOf(pages[index - 1]!) !== sizeOf(page)) {
			const run = [page];
			for (
				let next = index + 1;
				next < pages.length && sizeOf(pages[next]!) === sizeOf(page);
				next++
			)
				run.push(pages[next]!);
			currentLayout = layouts[0];
			sections.push(withLayout(sectionFor(run, area, repeated, blocks.length), currentLayout));
		}
		items.forEach((item, at) => {
			const layout = layouts[at];
			if (layoutKey(layout) !== layoutKey(currentLayout)) {
				const { continuous: _continuous, ...base } = sections[sections.length - 1]!;
				sections.push({ ...withLayout(base, layout), start: blocks.length, continuous: true });
				currentLayout = layout;
			}
			blocks.push(item);
		});
	});
	return { blocks, sections, trailingBlankPages: blankRun };
}
