// Takes bookmarks out of a story: every edge and name of them, in its paragraphs, table cells,
// text boxes and group shapes. The editor does this itself in the story it shows
// (`bookmark-commands.ts`); this is for the stories that are only in the model.
import { mapBlockParagraphsDeep } from './document-paragraphs';
import type { Block, Paragraph, TextRun } from './model';
import { anchorsCurrent, paragraphAnchors } from './text-anchors';
import type { TextFrame } from './text-box-bookmarks';

/** A drawing or group member without the bookmarks `matches` accepts, or itself when it has none. */
export function withoutFrameBookmarks<T extends TextFrame>(
	frame: T,
	matches: (name: string) => boolean,
): T {
	const { textBoxContent: content, shape } = frame;
	const blocks = content && withoutBookmarks(content.blocks, matches);
	const members = shape?.groupChildren;
	const groupChildren = members?.map((member) => withoutFrameBookmarks(member, matches));
	const regrouped = groupChildren?.some((member, index) => member !== members?.[index]);
	if (blocks === content?.blocks && !regrouped) return frame;
	return {
		...frame,
		...(content && { textBoxContent: { ...content, blocks } }),
		...(regrouped && { shape: { ...shape, groupChildren } }),
	};
}

/**
 * `blocks` without the bookmarks `matches` accepts, their text staying. Returns `blocks` itself
 * when they hold none.
 */
export function withoutBookmarks(blocks: Block[], matches: (name: string) => boolean): Block[] {
	let changed = false;
	const visit = (paragraph: Paragraph): Paragraph => {
		const { bookmarkAnchors } = paragraph;
		const drawn = paragraph.runs.map((run) => {
			const image = run.image && withoutFrameBookmarks(run.image, matches);
			return image === run.image ? run : { ...run, image };
		}) as TextRun[];
		const runs = drawn.some((run, index) => run !== paragraph.runs[index]) ? drawn : paragraph.runs;
		const names = paragraph.bookmarks?.filter((name) => !matches(name));
		const anchors = bookmarkAnchors?.anchors.filter(({ name }) => !matches(name));
		const fewer =
			names?.length !== paragraph.bookmarks?.length ||
			anchors?.length !== bookmarkAnchors?.anchors.length;
		if (runs === paragraph.runs && !fewer) return paragraph;
		changed = true;
		const current: boolean = anchorsCurrent(paragraph.runs, bookmarkAnchors);
		return {
			...paragraph,
			runs,
			...(names && { bookmarks: names }),
			// An empty list says that the paragraph's markers go, so it stays. Anchors that were not
			// placed among these runs must not seem to be.
			...(bookmarkAnchors &&
				anchors && {
					bookmarkAnchors: current
						? paragraphAnchors(runs, anchors)
						: { basis: bookmarkAnchors.basis, anchors },
				}),
		};
	};
	const next = mapBlockParagraphsDeep(blocks, visit);
	return changed ? next : blocks;
}
