// Takes bookmarks out of a story: every edge and name of them, in its paragraphs, table cells and
// text boxes. The editor does this itself in the story it shows (`bookmark-commands.ts`); this is
// for the stories that are only in the model.
import { mapBlockParagraphsDeep } from './document-paragraphs';
import type { Block, Paragraph, TextRun } from './model';
import { anchorsCurrent, paragraphAnchors } from './text-anchors';

/**
 * `blocks` without the bookmarks `matches` accepts, their text staying. Returns `blocks` itself
 * when they hold none.
 */
export function withoutBookmarks(blocks: Block[], matches: (name: string) => boolean): Block[] {
	let changed = false;
	const inBoxes = (runs: TextRun[]): TextRun[] => {
		let edited = false;
		const next = runs.map((run) => {
			const content = run.image?.textBoxContent;
			if (!content) return run;
			const inner = withoutBookmarks(content.blocks, matches);
			if (inner === content.blocks) return run;
			edited = true;
			return { ...run, image: { ...run.image!, textBoxContent: { ...content, blocks: inner } } };
		});
		return edited ? next : runs;
	};
	const visit = (paragraph: Paragraph): Paragraph => {
		const { bookmarkAnchors } = paragraph;
		const runs = inBoxes(paragraph.runs);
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
