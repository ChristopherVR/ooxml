// The stories Find and Replace searches: the main document, the headers and footers, the
// footnotes, the endnotes, the comments and the text boxes. Headers and footers follow Word's
// story-type order (even header, primary header, even footer, primary footer, first-page header,
// first-page footer), each through every section that has its own. The order of the stories
// themselves is not confirmed against Word's dialog. The list is story-neutral: it carries each
// story's blocks (or a comment's text), and the editor matches them with the same `findMatches`.
import type { Block, DocumentModel } from './model';
import type { HeaderFooterContent } from './section-model';

export type FindHeaderFooterSlot = 'default' | 'first' | 'even';

export type FindStory =
	| { readonly kind: 'main' }
	| { readonly kind: 'textBoxes' }
	| {
			readonly kind: 'footnote' | 'endnote';
			readonly id: string;
			readonly blocks: readonly Block[];
	  }
	| {
			readonly kind: 'comment';
			readonly id: string;
			/** The comment's plain text, one line per paragraph. */
			readonly text: string;
	  }
	| {
			readonly kind: 'header' | 'footer';
			readonly slot: FindHeaderFooterSlot;
			/** The section that owns the part; later sections that inherit it are not listed again. */
			readonly sectionIndex: number;
			readonly blocks: readonly Block[];
	  };

/**
 * The Find dialog's Find In choices, by Word's names: Main Document, Headers and Footers, Comments,
 * Footnotes, Endnotes and Text Boxes; `all` is the default, every story.
 */
export type FindScope =
	| 'all'
	| 'main'
	| 'headersFooters'
	| 'comments'
	| 'footnotes'
	| 'endnotes'
	| 'textBoxes';

/** The Find In choices in the order the dialog lists them. */
export const FIND_SCOPES: readonly Exclude<FindScope, 'all'>[] = [
	'main',
	'headersFooters',
	'comments',
	'footnotes',
	'endnotes',
	'textBoxes',
];

/** The Find In choice a story belongs to; a text box inside a header or note stays with it. */
export function findStoryScope(story: FindStory): Exclude<FindScope, 'all'> {
	switch (story.kind) {
		case 'header':
		case 'footer':
			return 'headersFooters';
		case 'comment':
			return 'comments';
		case 'footnote':
			return 'footnotes';
		case 'endnote':
			return 'endnotes';
		default:
			return story.kind;
	}
}

/** Word's story-type order for headers and footers. */
const HEADER_FOOTER_ORDER: ReadonlyArray<readonly ['header' | 'footer', FindHeaderFooterSlot]> = [
	['header', 'even'],
	['header', 'default'],
	['footer', 'even'],
	['footer', 'default'],
	['header', 'first'],
	['footer', 'first'],
];

/** Every story of the document in search order; a header or footer part shared by sections is listed once. */
export function findStories(model: DocumentModel): FindStory[] {
	const stories: FindStory[] = [{ kind: 'main' }];
	const seen = new Set<HeaderFooterContent | string>();
	for (const [kind, slot] of HEADER_FOOTER_ORDER) {
		(model.sections ?? []).forEach((section, sectionIndex) => {
			const content = section[kind === 'header' ? 'headers' : 'footers']?.[slot];
			if (!content || seen.has(content) || (content.partName && seen.has(content.partName))) return;
			seen.add(content);
			if (content.partName) seen.add(content.partName);
			stories.push({ kind, slot, sectionIndex, blocks: content.blocks });
		});
	}
	for (const note of model.footnotes ?? [])
		stories.push({ kind: 'footnote', id: note.id, blocks: note.blocks });
	for (const note of model.endnotes ?? [])
		stories.push({ kind: 'endnote', id: note.id, blocks: note.blocks });
	for (const comment of model.comments ?? [])
		stories.push({ kind: 'comment', id: comment.id, text: comment.text });
	stories.push({ kind: 'textBoxes' });
	return stories;
}

/** A stable identity for a story within one model. */
export function findStoryKey(story: FindStory): string {
	switch (story.kind) {
		case 'main':
		case 'textBoxes':
			return story.kind;
		case 'footnote':
		case 'endnote':
		case 'comment':
			return `${story.kind}:${story.id}`;
		default:
			return `${story.kind}:${story.sectionIndex}:${story.slot}`;
	}
}

/**
 * The story range a story belongs to, as Word groups them: all footnotes are one story, all
 * endnotes another, all comments and all text boxes one each; each header or footer part is its own.
 */
export function findStoryGroup(story: FindStory): string {
	return story.kind === 'footnote' || story.kind === 'endnote' || story.kind === 'comment'
		? story.kind
		: findStoryKey(story);
}
