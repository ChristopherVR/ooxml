/**
 * A page number Word shows from page 2 on (a different first page whose first-page footer is
 * empty) appears on a single page of a two-page PDF, so `extractStories`, which needs a running
 * line on two pages, leaves it in the body (#736). Such a line becomes a header or footer shown
 * on the later pages only (`w:titlePg` with an empty first-page story).
 */
import type { Line } from './lines';
import type { PictureBlock } from './package';
import { BAND, type RepeatedStory } from './stories';

interface LaterPage {
	index: number;
	width: number;
	height: number;
	lines: Line[];
	pictures: (PictureBlock & { x: number })[];
	tables: readonly { top: number; bottom: number }[];
	scanned?: true;
}

const EDGE = String.raw`[\s.()[\]\-\u2013\u2014]*`;
const PAGE_NUMBER = new RegExp(
	`^${EDGE}(?:\\p{L}{1,12}\\.?\\s*)?(\\d+)(?:\\s*(?:\\/|\\p{L}{1,5})\\s*(\\d+))?${EDGE}$`,
	'u',
);

/** Whether `text` reads as the number of page `page` (1-based): "2", "- 2 -", "Page 2 of 3", "2 / 3". */
export function readsAsPageNumber(text: string, page: number): boolean {
	const match = PAGE_NUMBER.exec(text.trim());
	if (!match || Number(match[1]) !== page) return false;
	return match[2] === undefined || Number(match[2]) >= page;
}

/**
 * Takes the page number of page 2 of a two-page PDF that shows none on page 1 off the page and
 * returns it as a later-pages story. Only a lone line in the head or foot band that reads as that
 * page's number qualifies, and only for a kind `repeated` has no story of. When the page holds
 * nothing else, the pictures anchored on it (a page-sized background) go with the story, which
 * shows on that page only: left there, they would anchor to page 1's text.
 */
export function laterPagesStories(
	pages: LaterPage[],
	repeated: readonly RepeatedStory[],
	anchors: Map<number, PictureBlock[]>,
): RepeatedStory[] {
	if (pages.length !== 2) return [];
	const [first, second] = pages as [LaterPage, LaterPage];
	if (second.scanned || first.width !== second.width || first.height !== second.height) return [];
	const stories: RepeatedStory[] = [];
	for (const kind of ['header', 'footer'] as const) {
		if (repeated.some((story) => story.kind === kind)) continue;
		const inBand = (line: Line, height: number) =>
			kind === 'header' ? line.bottom < height * BAND : line.top > height * (1 - BAND);
		const band = second.lines.filter((line) => inBand(line, second.height));
		const line = band[0];
		const numbered = (other: Line) => readsAsPageNumber(other.text, other.page + 1);
		if (band.length !== 1 || !line || !numbered(line)) continue;
		// Page 1 numbered in its own way: not a page left without a number.
		if (first.lines.some((other) => inBand(other, first.height) && numbered(other))) continue;
		second.lines = second.lines.filter((other) => other !== line);
		stories.push({
			kind,
			lines: [line],
			distance: Math.max(0, kind === 'header' ? line.top : second.height - line.bottom),
			laterPages: true,
		});
	}
	const pictures = anchors.get(second.index);
	if (stories[0] && pictures && !second.lines.length && !second.tables.length) {
		stories[stories.length - 1]!.pictures = pictures;
		anchors.delete(second.index);
	}
	return stories;
}
