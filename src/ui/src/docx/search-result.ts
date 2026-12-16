// What Find shows of a match outside the document: the story it is in (the name beside the Find
// dialog's count) and, for the Navigation pane's Results list, the words around it.
import type { FindStory } from 'ooxml-core/docx/ui';
import type { StoryMatch } from './search-stories';

/** The story a match is in: what the Find dialog names beside its count. */
export interface SearchStoryInfo {
	readonly kind: 'main' | 'footnote' | 'endnote' | 'comment' | 'textBoxes' | 'header' | 'footer';
	/** Headers and footers: `default`, `first` or `even`. */
	readonly slot?: 'default' | 'first' | 'even';
	/** Headers and footers: the zero-based section that owns the part. */
	readonly sectionIndex?: number;
}

/** One match as the Navigation pane's Results list shows it: its story and its context. */
export interface SearchResult {
	/** Its index among the matches, for `selectResult`. */
	readonly index: number;
	readonly story: SearchStoryInfo;
	/** Up to 40 characters of its paragraph before the match, the match, and up to 40 after. */
	readonly before: string;
	readonly text: string;
	readonly after: string;
	/** A text box match (the box is selected, not the text). */
	readonly textBox: boolean;
}

/** The story of a unit, as `SearchStatus.story` names it. */
export function storyInfo(story: FindStory): SearchStoryInfo {
	return story.kind === 'header' || story.kind === 'footer'
		? { kind: story.kind, slot: story.slot, sectionIndex: story.sectionIndex }
		: { kind: story.kind };
}

const CONTEXT = 40;

/** A match with its story and up to `CONTEXT` characters of its paragraph on each side. */
export function searchResult(match: StoryMatch, index: number): SearchResult {
	const { doc } = match.unit;
	const $from = doc.resolve(match.from);
	const $to = doc.resolve(match.to);
	const start = Math.max(0, $from.parentOffset - CONTEXT);
	const end = Math.min($to.parent.content.size, $to.parentOffset + CONTEXT);
	return {
		index,
		story: storyInfo(match.unit.story),
		before: $from.parent.textBetween(start, $from.parentOffset, ' ', ''),
		text: doc.textBetween(match.from, match.to, ' ', ''),
		after: $to.parent.textBetween($to.parentOffset, end, ' ', ''),
		textBox: match.unit.textBoxPos !== undefined,
	};
}
