// Replace and Replace All across stories. Every story's text is kept in the body document (its
// attributes hold the headers, footers, notes and comments), so a Replace All is one body
// transaction and one undo step: the body's text, its text boxes, each closed header, footer and
// note rewritten from its model copy, and the comments. A match in an open header, footer or note
// editor (Replace on the active match) is replaced in that editor, as typing there would be.
import { closeHistory } from 'prosemirror-history';
import { TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { Block, DocumentModel, ReplaceFormatPatch } from 'ooxml-core/docx';
import {
	commentThreadsFromDoc,
	editCommentText,
	expectDefined,
	replacementParts,
	setCommentThreads,
	type FindStory,
} from 'ooxml-core/docx/ui';
import { replaceTargets, type ReplacementTarget } from './search-document';
import { writeHeaderFooter, writeNotes } from './parts-story-writes';
import {
	replacedLines,
	replacedStoryBlocks,
	rewriteTextBox,
	type SearchUnit,
	type StoryMatch,
	type TextBoxReplacement,
} from './search-stories';

export type HeaderFooterStory = Extract<FindStory, { kind: 'header' | 'footer' }>;

/** How Find reaches the stories outside the body; the editor provides it. */
export interface SearchStoryHost {
	model(): DocumentModel;
	/** The open header, footer or note editor, keyed like `findStoryKey`. */
	openStory(): { key: string; view: EditorView } | undefined;
	/** Shows the story and selects `from`..`to` in its editor when it can open one. */
	showStory(story: FindStory, from: number, to: number): void;
	/** Closes an open story editor; does nothing when none is open. */
	closeStory(): void;
	/** Headers, footers and notes are locked in collaboration and forms protection. */
	canEditStories(): boolean;
	/**
	 * Shows a comment (the Comments pane on its thread, its anchor selected) with `match`, a range of
	 * the comment's text, marked.
	 */
	showComment?(id: string, match: { start: number; length: number }): void;
	/** Takes the mark `showComment` left away. */
	clearComment?(): void;
	/**
	 * The reviewer Replace changes comments as: a comment changes only when this author may edit it.
	 * Undefined while comments are locked.
	 */
	commentAuthor?(): string | undefined;
}

interface Entry {
	readonly match: StoryMatch;
	readonly target: ReplacementTarget;
}

function byUnit(entries: readonly Entry[]): Map<SearchUnit, ReplacementTarget[]> {
	const units = new Map<SearchUnit, ReplacementTarget[]>();
	for (const entry of entries) {
		const list = units.get(entry.match.unit) ?? [];
		list.push(entry.target);
		units.set(entry.match.unit, list);
	}
	return units;
}

/**
 * One transaction over an open story editor, for its text and its text boxes, the caret after
 * the first text replacement.
 */
function replaceInView(
	view: EditorView,
	text: readonly Entry[],
	boxes: readonly Entry[],
	replaceFormat?: ReplaceFormatPatch,
): number {
	const transaction = replaceTargets(
		view.state,
		text.map((entry) => entry.target),
		replaceFormat,
	);
	let count = text.length;
	for (const [unit, targets] of byUnit(boxes))
		if (rewriteTextBox(transaction, { unit, targets })) count += targets.length;
	const first = text[0]?.match;
	if (first) {
		const cursor = transaction.mapping.map(first.to, 1);
		transaction.setSelection(TextSelection.near(transaction.doc.resolve(cursor))).scrollIntoView();
	}
	if (transaction.docChanged) view.dispatch(closeHistory(transaction));
	return count;
}

/** Each closed header, footer and note with matches, written into `tr`; the count replaced. */
function writeStories(
	tr: Transaction,
	model: DocumentModel,
	entries: readonly Entry[],
	replaceFormat?: ReplaceFormatPatch,
): number {
	const stories = new Map<string, { unit?: SearchUnit; text: Entry[]; boxes: Entry[] }>();
	for (const entry of entries) {
		const { unit } = entry.match;
		const key = unit.ownerKey ?? unit.key;
		const story = stories.get(key) ?? { text: [], boxes: [] };
		if (unit.ownerKey) story.boxes.push(entry);
		else {
			story.unit = unit;
			story.text.push(entry);
		}
		stories.set(key, story);
	}
	let count = 0;
	const notes = { footnote: new Map<string, Block[]>(), endnote: new Map<string, Block[]>() };
	for (const { unit: own, text, boxes } of stories.values()) {
		// A story whose own text has no match is still the owner of its text boxes' matches.
		const unit = own ?? ownerUnit(expectDefined(boxes[0], 'text box match').match.unit);
		const { story } = unit;
		const replaced = replacedStoryBlocks(
			unit,
			text.map((entry) => entry.target),
			[...byUnit(boxes)].map(([box, targets]): TextBoxReplacement => ({ unit: box, targets })),
			replaceFormat,
		);
		if (!replaced.count) continue;
		count += replaced.count;
		if (story.kind === 'footnote' || story.kind === 'endnote')
			notes[story.kind].set(story.id, replaced.blocks);
		else if (story.kind === 'header' || story.kind === 'footer')
			model = writeHeaderFooter(
				tr,
				model,
				story.kind === 'header' ? 'headers' : 'footers',
				story.slot,
				story.sectionIndex,
				replaced.blocks,
			);
	}
	for (const kind of ['footnote', 'endnote'] as const)
		if (notes[kind].size) model = writeNotes(tr, model, kind, notes[kind]);
	return count;
}

/** The story unit a text box inside a header, footer or note belongs to. */
function ownerUnit(box: SearchUnit): SearchUnit {
	return {
		story: box.story,
		key: expectDefined(box.ownerKey, 'text box owner'),
		group: box.group,
		scope: box.scope,
		doc: expectDefined(box.ownerDoc, 'text box owner document'),
		replaceable: true,
	};
}

/** The comments with matches that `author` may edit, rewritten into `tr`; the count replaced. */
function writeComments(tr: Transaction, author: string, entries: readonly Entry[]): number {
	const comments = commentThreadsFromDoc(tr.doc);
	if (!comments) return 0;
	let count = 0;
	const next = [...comments];
	for (const [unit, targets] of byUnit(entries)) {
		const index = next.findIndex(
			(comment) => unit.story.kind === 'comment' && comment.id === unit.story.id,
		);
		const comment = next[index];
		if (!comment || !unit.replaceable) continue;
		const edited = editCommentText(
			comment,
			author,
			comment.text,
			replacedLines(unit, targets).join('\n'),
		);
		if (!edited) continue;
		next[index] = edited;
		count += targets.length;
	}
	if (count) setCommentThreads(tr, next);
	return count;
}

/**
 * Applies the replacement to `matches` (in search order) and returns how many were replaced. A
 * story that cannot change (read-only text boxes, locked headers and notes, another reviewer's
 * comment) is skipped. Throws `FindPatternError` before changing anything when the replacement is
 * invalid.
 */
export function applyReplacements(
	view: EditorView,
	host: SearchStoryHost | undefined,
	matches: readonly StoryMatch[],
	options: {
		readonly replacement: string;
		readonly wildcards: boolean;
		readonly replaceFormat?: ReplaceFormatPatch;
	},
): number {
	const entries: Entry[] = matches.map((match) => ({
		match,
		target: {
			from: match.from,
			to: match.to,
			parts: replacementParts(options.replacement, match, options.wildcards),
		},
	}));
	const open = host?.openStory();
	const main: Entry[] = [];
	const boxes: Entry[] = [];
	const stories: Entry[] = [];
	const inOpen: Entry[] = [];
	const inOpenBoxes: Entry[] = [];
	const comments: Entry[] = [];
	for (const entry of entries) {
		const { unit } = entry.match;
		if (unit.key === 'main') main.push(entry);
		else if (!host) continue;
		else if (unit.story.kind === 'textBoxes') boxes.push(entry);
		else if (unit.story.kind === 'comment') comments.push(entry);
		else if (open && unit.key === open.key) inOpen.push(entry);
		else if (open && unit.ownerKey === open.key) inOpenBoxes.push(entry);
		else stories.push(entry);
	}
	let count =
		open && (inOpen.length || inOpenBoxes.length) && host?.canEditStories()
			? replaceInView(open.view, inOpen, inOpenBoxes, options.replaceFormat)
			: 0;
	const tr = main.length
		? replaceTargets(
				view.state,
				main.map((entry) => entry.target),
				options.replaceFormat,
			)
		: view.state.tr;
	count += main.length;
	for (const [unit, targets] of byUnit(boxes))
		if (rewriteTextBox(tr, { unit, targets })) count += targets.length;
	if (stories.length && host?.canEditStories())
		count += writeStories(tr, host.model(), stories, options.replaceFormat);
	const author = comments.length ? host?.commentAuthor?.() : undefined;
	if (author) count += writeComments(tr, author, comments);
	if (!tr.docChanged) return count;
	const first = main[0]?.match;
	if (first)
		tr.setSelection(
			TextSelection.near(tr.doc.resolve(tr.mapping.map(first.to, 1))),
		).scrollIntoView();
	view.dispatch(closeHistory(tr));
	return count;
}
