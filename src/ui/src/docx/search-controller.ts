import { NodeSelection, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { hasFormatCriteria, hasReplaceFormat, type ReplaceFormatPatch } from 'ooxml-core/docx';
import {
	expectDefined,
	FIND_SCOPES,
	FindPatternError,
	refusesFormatting,
	type FindOptions,
	type FindScope,
} from 'ooxml-core/docx/ui';
import { MatchSelection, matchSelection } from './match-selection';
import { findDocumentMatches } from './search-document';
import {
	findUnitMatches,
	mainUnits,
	searchUnits,
	type SearchUnit,
	type StoryMatch,
} from './search-stories';
import { applyReplacements, type SearchStoryHost } from './search-story-replace';
import { searchResult, storyInfo, type SearchResult, type SearchStoryInfo } from './search-result';

export type { SearchStoryHost } from './search-story-replace';
export type { FindScope } from 'ooxml-core/docx/ui';
export type { SearchResult, SearchStoryInfo } from './search-result';

export interface SearchMatch {
	from: number;
	to: number;
}

export interface SearchStatus {
	query: string;
	/** True when active Format > Font/Paragraph/Style criteria are set (enables format-only Find). */
	hasFormat: boolean;
	count: number;
	active: number;
	readOnly: boolean;
	/** The query is a wildcard pattern Word would reject; nothing matches it. */
	invalid: boolean;
	/** How many matches `selectAll` could select: those in the text of the main document. */
	selectable: number;
	/** How many matches are selected together, while they are. */
	selected?: number;
	/** The story of the active match, when there is one. */
	story?: SearchStoryInfo;
	/** The Find In choice the search is limited to (`all` searches every story). */
	scope: FindScope;
}

/** The Find options of the dialog: Match case, whole words, wildcards and the rest of More >>. */
export type SearchOptions = FindOptions;

/**
 * A match Find selected outside an editor caret (a text box, a comment, a story it could not
 * open): the unit and range of the match, and the selection placing it left in the body (`main`)
 * or in an open story editor; any other selection means the user moved on.
 */
interface Placed {
	readonly key: string;
	readonly from: number;
	readonly to: number;
	readonly host: string;
	readonly selection: SearchMatch;
}

/**
 * Find and Replace over the body and, given a story host, the other stories in Word's order (see
 * `findStories`): Find Next runs off the end of one story into the next and wraps to the body.
 */
export class SearchController {
	private query = '';
	private options: SearchOptions = {};
	private units: SearchUnit[] = [];
	private matches: StoryMatch[] = [];
	private activeIndex = -1;
	private invalid = false;
	private placed: Placed | undefined;
	private scope: FindScope;

	constructor(
		private readonly getView: () => EditorView | undefined,
		private readonly stories?: SearchStoryHost,
	) {
		this.scope = stories ? 'all' : 'main';
	}

	get status(): SearchStatus {
		const story = this.matches[this.activeIndex]?.unit.story;
		const selection = this.getView()?.state.selection;
		const selectable = this.matches.filter(({ unit }) => unit.key === 'main').length;
		// The matches of an earlier search stay selected until the user selects something else.
		const together =
			selection instanceof MatchSelection &&
			this.activeIndex >= 0 &&
			selection.ranges.length === selectable;
		return {
			query: this.query,
			hasFormat: hasFormatCriteria(this.options.format),
			count: this.matches.length,
			active: this.activeIndex < 0 ? 0 : this.activeIndex + 1,
			readOnly: !this.getView()?.editable,
			invalid: this.invalid,
			selectable,
			...(together && { selected: selectable }),
			...(story && { story: storyInfo(story) }),
			scope: this.scope,
		};
	}

	/** Limits Find, Replace and the results to one Find In choice (`all`, the default, is every story). */
	setScope(scope: FindScope): SearchStatus {
		this.scope = this.stories ? scope : 'main';
		return this.refresh();
	}

	/** The Find In choices this document has, in the dialog's order (Main Document always). */
	scopes(): Exclude<FindScope, 'all'>[] {
		const view = this.getView();
		if (!view || !this.stories) return ['main'];
		const present = new Set(
			searchUnits(view.state.doc, this.stories.model()).map((unit) => unit.scope),
		);
		return FIND_SCOPES.filter((scope) => scope === 'main' || present.has(scope));
	}

	/** Every match with its story and context, in search order. */
	results(): SearchResult[] {
		return this.matches.map(searchResult);
	}

	/** Selects the match at `index` of `results()`, as Find Next would reach it. */
	selectResult(index: number): SearchMatch | null {
		if (!this.getView() || !this.matches[index]) return null;
		return this.select(index);
	}

	search(query: string, options: SearchOptions = this.options): SearchStatus {
		if (query !== this.query) this.stories?.clearComment?.();
		this.query = query;
		this.options = options;
		return this.refresh();
	}

	refresh(): SearchStatus {
		const view = this.getView();
		this.matches = [];
		this.units = [];
		this.invalid = false;
		if (view && (this.query || hasFormatCriteria(this.options.format))) {
			const open = this.stories?.openStory();
			const units = (this.units = this.stories
				? searchUnits(
						view.state.doc,
						this.stories.model(),
						open && { key: open.key, doc: open.view.state.doc },
						this.scope,
					)
				: mainUnits(view.state.doc));
			try {
				this.matches = findUnitMatches(units, this.query, this.options);
			} catch (error) {
				if (!(error instanceof FindPatternError)) throw error;
				this.invalid = true;
			}
		}
		this.activeIndex = this.indexAtSelection();
		return this.status;
	}

	/** Takes away the mark on a comment match; Find closing leaves nothing marked. */
	clearMarks(): void {
		this.stories?.clearComment?.();
	}

	findNext(): SearchMatch | null {
		this.refresh();
		if (!this.getView() || !this.matches.length) return null;
		let next = this.activeIndex + 1;
		if (this.activeIndex < 0) {
			const cursor = this.cursor();
			next = this.matches.findIndex(
				(match) =>
					match.order > cursor.order || (match.order === cursor.order && match.from >= cursor.pos),
			);
			if (next < 0) next = 0;
		}
		return this.select(next % this.matches.length);
	}

	findPrevious(): SearchMatch | null {
		this.refresh();
		if (!this.getView() || !this.matches.length) return null;
		let previous = this.activeIndex - 1;
		if (this.activeIndex < 0) {
			const cursor = this.cursor();
			previous = -1;
			for (let index = this.matches.length - 1; index >= 0; index--) {
				const match = this.matches[index]!;
				if (
					match.order < cursor.order ||
					(match.order === cursor.order && match.from < cursor.pos)
				) {
					previous = index;
					break;
				}
			}
			if (previous < 0) previous = this.matches.length - 1;
		}
		return this.select((previous + this.matches.length) % this.matches.length);
	}

	/**
	 * Selects every match in the text of the main document together, for formatting, copying or
	 * deleting them; the count selected. The other stories are edited one at a time, in editors of
	 * their own, so their matches cannot be part of one selection.
	 */
	selectAll(): number {
		this.refresh();
		const view = this.getView();
		const ranges = this.matches.filter(({ unit }) => unit.key === 'main');
		if (!view || !ranges.length) return 0;
		this.placed = undefined;
		this.stories?.clearComment?.();
		this.stories?.closeStory();
		const { doc, tr } = view.state;
		view.dispatch(tr.setSelection(matchSelection(doc, ranges)).scrollIntoView());
		this.refresh();
		return ranges.length;
	}

	replaceOne(replacement: string, replaceFormat?: ReplaceFormatPatch): boolean {
		const view = this.getView();
		if (!view?.editable || (!this.query && !hasFormatCriteria(this.options.format))) return false;
		this.refresh();
		if (this.activeIndex < 0 && !this.findNext()) return false;
		const match = this.matches[this.activeIndex];
		if (!match) return false;
		return this.replace(view, [match], replacement, replaceFormat) > 0;
	}

	replaceAll(replacement: string, replaceFormat?: ReplaceFormatPatch): number {
		const view = this.getView();
		if (!view?.editable || (!this.query && !hasFormatCriteria(this.options.format))) return 0;
		this.refresh();
		if (!this.matches.length) return 0;
		if (this.matches.some((match) => match.unit.key !== 'main')) this.stories?.closeStory();
		return this.replace(view, [...this.matches], replacement, replaceFormat);
	}

	/** A placed match, the open story's selection, or the body caret, as a search-order position. */
	private cursor(): { order: number; pos: number } {
		const orderOf = (key: string) => this.units.findIndex((unit) => unit.key === key);
		const placed = this.currentPlaced();
		if (placed && orderOf(placed.key) >= 0) return { order: orderOf(placed.key), pos: placed.from };
		const open = this.stories?.openStory();
		if (open && orderOf(open.key) >= 0)
			return { order: orderOf(open.key), pos: open.view.state.selection.from };
		const main = orderOf('main');
		return main < 0
			? { order: -1, pos: 0 }
			: { order: main, pos: this.getView()?.state.selection.from ?? 0 };
	}

	/** Where a selection is: the open story editor, or the body (`main`). */
	private selectionHost(): { key: string; selection: SearchMatch } | undefined {
		const open = this.stories?.openStory();
		if (open) return { key: open.key, selection: open.view.state.selection };
		const selection = this.getView()?.state.selection;
		return selection && { key: 'main', selection };
	}

	private currentPlaced(): Placed | undefined {
		const placed = this.placed;
		const host = this.selectionHost();
		if (!placed || !host || host.key !== placed.host) return undefined;
		const { from, to } = host.selection;
		return from === placed.selection.from && to === placed.selection.to ? placed : undefined;
	}

	private indexAtSelection(): number {
		const same = (key: string, range: SearchMatch) => (match: StoryMatch) =>
			match.unit.key === key && match.from === range.from && match.to === range.to;
		const placed = this.currentPlaced();
		if (placed) return this.matches.findIndex(same(placed.key, placed));
		const host = this.selectionHost();
		return host ? this.matches.findIndex(same(host.key, host.selection)) : -1;
	}

	private select(index: number): SearchMatch {
		const view = this.getView()!;
		const match = expectDefined(this.matches[index], 'search match');
		const { unit } = match;
		// Records the selection the match left, when no editor selects the match's text itself.
		const place = () => {
			const host = this.selectionHost();
			if (host)
				this.placed = {
					key: unit.key,
					from: match.from,
					to: match.to,
					host: host.key,
					selection: { from: host.selection.from, to: host.selection.to },
				};
		};
		this.placed = undefined;
		// Selecting re-enters `refresh` through the editor's change handlers, so the placed match is
		// recorded before the next refresh reads it and the active index is settled afterwards.
		const { story } = unit;
		if (story.kind !== 'comment') this.stories?.clearComment?.();
		if (unit.key === 'main' || story.kind === 'textBoxes' || story.kind === 'comment') {
			this.stories?.closeStory();
			if (story.kind === 'comment') this.stories?.showComment?.(story.id, commentRange(match));
			else {
				const { doc } = view.state;
				const selection =
					unit.textBoxPos === undefined
						? TextSelection.create(doc, match.from, match.to)
						: NodeSelection.create(doc, unit.textBoxPos);
				view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
			}
			if (unit.key !== 'main') place();
		} else if (unit.textBoxPos !== undefined) {
			// A text box in a header, footer or note: its story opens with the box selected.
			this.stories?.showStory(story, unit.textBoxPos, unit.textBoxPos + 1);
			place();
		} else {
			this.stories?.showStory(story, match.from, match.to);
			if (this.stories?.openStory()?.key !== unit.key) place();
		}
		const settled = this.indexAtSelection();
		this.activeIndex = settled < 0 ? index : settled;
		return match;
	}

	/** Replaces the matches, one undoable step per story; the count replaced, 0 if invalid. */
	private replace(
		view: EditorView,
		matches: StoryMatch[],
		replacement: string,
		replaceFormat?: ReplaceFormatPatch,
	): number {
		if (hasReplaceFormat(replaceFormat) && refusesFormatting(view)) return 0;
		try {
			const count = applyReplacements(view, this.stories, matches, {
				replacement,
				wildcards: Boolean(this.options.wildcards),
				...(replaceFormat ? { replaceFormat } : {}),
			});
			this.placed = undefined;
			this.refresh();
			return count;
		} catch (error) {
			if (!(error instanceof FindPatternError)) throw error;
			this.invalid = true;
			return 0;
		}
	}
}

/** A comment match as characters of the comment's text, whose lines are the unit's paragraphs. */
function commentRange({ unit, from, to }: StoryMatch): { start: number; length: number } {
	const start = unit.doc.textBetween(0, from, '\n').length;
	return { start, length: unit.doc.textBetween(0, to, '\n').length - start };
}

/** Every match of a query in the document, as ranges (Find without its replacement details). */
export function findTextMatches(
	doc: Parameters<typeof findDocumentMatches>[0],
	query: string,
	options: SearchOptions = {},
): SearchMatch[] {
	return findDocumentMatches(doc, query, options).map(({ from, to }) => ({ from, to }));
}
