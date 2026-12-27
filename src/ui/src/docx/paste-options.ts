/**
 * Word's Paste Options: after a paste the editor remembers the pasted range and what the
 * clipboard held, so Keep Source Formatting, Merge Formatting and Keep Text Only can paste it
 * again in place, as one undoable change. Typing, or Escape, ends the offer, as in Word.
 */
import type { InlineImage, WordPasteMode } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import {
	Fragment,
	Slice,
	type Mark,
	type Node as ProseMirrorNode,
	type ResolvedPos,
} from 'prosemirror-model';
import { Plugin, PluginKey, TextSelection, type Transaction } from 'prosemirror-state';
import { ReplaceStep } from 'prosemirror-transform';
import type { EditorView } from 'prosemirror-view';
import { clipboardRtf } from '../files/clipboard-rtf';
import { stageWordPictures } from './word-pictures';

export type PasteOption = WordPasteMode | 'text';

/** What the clipboard held for one paste. */
export interface PastePayload {
	html: string | null;
	text: string;
	pictures?: readonly (InlineImage | undefined)[];
}

export interface PastedRange {
	from: number;
	to: number;
	payload: PastePayload;
	option: PasteOption;
	/** The style of the paragraph the text was first pasted into, which Merge Formatting takes. */
	targetStyle: string;
}

/** Shared between the plugin's state and the commands that paste again. */
export class PasteController {
	/** The payload the next paste transaction comes from, captured before ProseMirror reads it. */
	payload: PastePayload | null = null;
	/** How the next paste is applied; `source` for an ordinary paste. */
	option: PasteOption = 'source';
	/** Set when pasting again: the first paste's destination style. */
	targetStyle: string | null = null;
}

export const pasteOptionsKey = new PluginKey<PastedRange | null>('dvePasteOptions');
const DISMISS = 'dismiss';

/** Emphasis, which Merge Formatting keeps where it is on a part of the pasted text only. */
const EMPHASIS_MARKS = ['bold', 'italic', 'underline', 'strike'];
/** What Merge Formatting always keeps, as it is more than the text's look (see below for the last). */
const CONTENT_MARKS = [
	'verticalAlign',
	'link',
	'field',
	'contentControl',
	'inlineCommentAnchors',
	'comment',
	'insertion',
	'deletion',
	'runProperties',
];
/** Run properties that say what the text is (a symbol, a tab), or that belong to its field. */
const CONTENT_PROPERTIES = new Set([
	'symbol',
	'symbols',
	'positionalTab',
	'literalSoftHyphens',
	'fieldFlags',
]);
/** The marks the pasted text takes from the text before the caret. */
const PRECEDING_MARKS = new Set([
	...EMPHASIS_MARKS,
	'verticalAlign',
	'highlight',
	'font',
	'characterStyle',
]);
/** Run properties that record where a run came from, which another run must not repeat. */
const RUN_RECORDS = new Set([
	'fieldInstanceId',
	'restoredRunPropertiesXml',
	'sourceRunPropertiesXml',
	'revisionSessionId',
	'formattingSessionId',
	'formatRevision',
	'insertion',
	'revision',
]);

/** `mark` with only the run properties `keep` accepts, or nothing when none is left. */
function runProperties(mark: Mark, keep: (key: string) => boolean): Mark[] {
	const props = Object.fromEntries(
		Object.entries((mark.attrs.props ?? {}) as Record<string, unknown>).filter(([key]) =>
			keep(key),
		),
	);
	return Object.keys(props).length ? [mark.type.create({ ...mark.attrs, props })] : [];
}

/**
 * The direct formatting and character style of the text right before `$from`: Word gives them to
 * text pasted with Merge Formatting or Keep Text Only. At the start of a paragraph there is none.
 */
export function precedingFormat($from: ResolvedPos): readonly Mark[] | undefined {
	const before = $from.nodeBefore;
	if (!before?.isText) return undefined;
	return before.marks.flatMap((mark) => {
		if (mark.type.name === 'runProperties')
			return runProperties(mark, (key) => !CONTENT_PROPERTIES.has(key) && !RUN_RECORDS.has(key));
		return PRECEDING_MARKS.has(mark.type.name) ? [mark] : [];
	});
}

/** The emphasis that is on some of the slice's text but not on all of it. */
function partialEmphasis(fragment: Fragment): Set<string> {
	const on = new Set<string>();
	const all = new Set(EMPHASIS_MARKS);
	fragment.descendants((node) => {
		if (!node.isText || !node.text?.trim()) return;
		for (const name of EMPHASIS_MARKS)
			if (node.marks.some((mark) => mark.type.name === name)) on.add(name);
			else all.delete(name);
	});
	return new Set([...on].filter((name) => !all.has(name)));
}

function mergeText(
	node: ProseMirrorNode,
	kept: ReadonlySet<string>,
	before: readonly Mark[],
): ProseMirrorNode {
	let marks = before;
	for (const mark of node.marks) {
		if (!kept.has(mark.type.name)) continue;
		if (mark.type.name !== 'runProperties') marks = mark.addToSet(marks);
		else
			for (const own of runProperties(mark, (key) => CONTENT_PROPERTIES.has(key))) {
				const other = own.type.isInSet(marks);
				const props = { ...other?.attrs.props, ...own.attrs.props };
				marks = own.type.create({ ...own.attrs, props }).addToSet(marks);
			}
	}
	// A property that switches emphasis off explicitly would contradict the emphasis kept.
	for (const mark of marks)
		if (mark.type.name === 'runProperties') {
			const rest = runProperties(mark, (key) => !marks.some((other) => other.type.name === key));
			marks = rest[0]?.addToSet(marks) ?? mark.removeFromSet(marks);
		}
	return node.mark(marks);
}

function mergeFragment(
	fragment: Fragment,
	style: string,
	kept: ReadonlySet<string>,
	before: readonly Mark[],
): Fragment {
	const nodes: ProseMirrorNode[] = [];
	fragment.forEach((node) => {
		if (node.isText) {
			nodes.push(mergeText(node, kept, before));
			return;
		}
		const content = mergeFragment(node.content, style, kept, before);
		if (node.type.name !== 'paragraph') {
			nodes.push(node.copy(content));
			return;
		}
		// The text takes the paragraph formatting of where it lands; lists and controls stay.
		const attrs = node.type.create().attrs;
		const { numId, ilvl, contentControl, outerContentControls } = node.attrs;
		nodes.push(
			node.type.create(
				{ ...attrs, style, numId, ilvl, contentControl, outerContentControls },
				content,
				node.marks,
			),
		);
	});
	return Fragment.from(nodes);
}

/**
 * A pasted slice as Merge Formatting pastes it into a paragraph styled `style`, after text
 * formatted as `before`. Microsoft documents the rule: most direct formatting goes, emphasis on
 * only a part of the selection stays, and the text takes the paragraph's style and the direct
 * formatting or character style of the text right before the caret.
 */
export function mergeSlice(slice: Slice, style: string, before: readonly Mark[] = []): Slice {
	const kept = new Set([...CONTENT_MARKS, ...partialEmphasis(slice.content)]);
	return new Slice(
		mergeFragment(slice.content, style, kept, before),
		slice.openStart,
		slice.openEnd,
	);
}

/** Text pasted with Keep Text Only: its lines take the style and formatting of where they land. */
function textSlice(slice: Slice, style: string, before: readonly Mark[] | undefined): Slice {
	// With no text before the caret, ProseMirror's own choice stands: the emphasis found there.
	const kept = new Set(before ? [] : [...EMPHASIS_MARKS, 'verticalAlign', 'link']);
	return new Slice(
		mergeFragment(slice.content, style, kept, before ?? []),
		slice.openStart,
		slice.openEnd,
	);
}

/** Whether a transaction is an edit that ends the offer (typing, deleting, another paste). */
function endsOffer(tr: Transaction): boolean {
	if (tr.getMeta(pasteOptionsKey) === DISMISS) return true;
	if (tr.getMeta('appendedTransaction')) return false;
	// Attribute repairs (paragraph ids, note numbers) only move the range.
	return tr.steps.some((step) => step instanceof ReplaceStep);
}

/** Tracks the last paste; `controller` is filled by the paste event and the clipboard commands. */
export function pasteOptionsPlugin(controller: PasteController): Plugin<PastedRange | null> {
	let pasteGeneration = 0;
	return new Plugin<PastedRange | null>({
		key: pasteOptionsKey,
		controller,
		state: {
			init: () => null,
			apply(tr, value, oldState, newState) {
				if (tr.getMeta('uiEvent') === 'paste' && tr.docChanged && controller.payload) {
					const range: PastedRange = {
						from: tr.mapping.map(oldState.selection.from, -1),
						to: newState.selection.to,
						payload: controller.payload,
						// A native text-only paste does not go through pastePayload. Mark the
						// available text choice instead of checking a disabled HTML command.
						option: controller.payload.html ? controller.option : 'text',
						targetStyle:
							controller.targetStyle ?? String(oldState.selection.$from.parent.attrs.style ?? ''),
					};
					controller.payload = null;
					controller.option = 'source';
					controller.targetStyle = null;
					return range;
				}
				if (!value) return null;
				if (endsOffer(tr)) return null;
				if (!tr.docChanged) return value;
				const from = tr.mapping.map(value.from, -1);
				const to = tr.mapping.map(value.to, 1);
				return to > from ? { ...value, from, to } : null;
			},
		},
		props: {
			handleDOMEvents: {
				paste(view, event) {
					const generation = ++pasteGeneration;
					const data = event.clipboardData;
					controller.payload = data
						? { html: data.getData('text/html') || null, text: data.getData('text/plain') }
						: null;
					const payload = controller.payload;
					if (!view.editable || !payload || data?.files?.length) return false;
					const rtf = clipboardRtf(data, payload.html ?? '', payload.text);
					if (rtf) {
						event.preventDefault();
						const { doc, selection } = view.state;
						controller.payload = null;
						void rtf.then((content) => {
							if (
								generation !== pasteGeneration ||
								view.isDestroyed ||
								!view.hasFocus() ||
								view.state.doc !== doc ||
								!selection.eq(view.state.selection)
							)
								return;
							if (content.html || content.text)
								pastePayload(view, content, content.html ? 'source' : 'text');
						});
						return true;
					}
					return false;
				},
			},
			transformPasted(slice, view) {
				const { $from } = view.state.selection;
				let result = slice;
				if (controller.option !== 'source') {
					const style = controller.targetStyle ?? $from.parent.attrs.style;
					const before = precedingFormat($from);
					result =
						controller.option === 'text'
							? textSlice(result, String(style ?? ''), before)
							: mergeSlice(result, String(style ?? ''), before);
				}
				// Pasting again over a range that began a paragraph replaces that paragraph too, so
				// its first paragraph takes the new choice's formatting rather than the old one's.
				if (
					controller.targetStyle !== null &&
					result.openStart > 0 &&
					$from.parentOffset === 0 &&
					result.content.firstChild?.type.name === 'paragraph'
				)
					result = new Slice(result.content, 0, result.openEnd);
				return result;
			},
		},
	});
}

const controllerOf = (view: EditorView): PasteController | undefined =>
	(pasteOptionsKey.get(view.state)?.spec as { controller?: PasteController } | undefined)
		?.controller;

/** Says what the paste that follows is of, when it was not made by the last paste event. */
export function pasteOptionsFor(view: EditorView, payload: PastePayload): void {
	const controller = controllerOf(view);
	if (controller) controller.payload = payload;
}

/** Pastes `payload` as `option` at the selection, recording it for Paste Options. */
export function pastePayload(
	view: EditorView,
	payload: PastePayload,
	option: PasteOption,
	targetStyle: string | null = null,
): boolean {
	if (!view.editable) return false;
	const controller = controllerOf(view);
	if (option === 'text' ? !payload.text : !payload.html) return false;
	if (controller) {
		if (option !== 'text' && payload.html && !payload.pictures) {
			const pictures = stageWordPictures(view, payload.html);
			if (pictures?.length) payload = { ...payload, pictures };
		}
		controller.payload = payload;
		controller.option = option;
		controller.targetStyle = targetStyle;
	}
	view.focus();
	try {
		return option === 'text' ? view.pasteText(payload.text) : view.pasteHTML(payload.html ?? '');
	} finally {
		if (controller) {
			controller.payload = null;
			controller.option = 'source';
			controller.targetStyle = null;
		}
	}
}

/** The last paste, while its Paste Options are on offer. */
export const pastedRange = (view: EditorView): PastedRange | null =>
	pasteOptionsKey.getState(view.state) ?? null;

/** Pastes the last paste again as `option`, replacing it as one undoable change. */
export function applyPasteOption(view: EditorView, option: PasteOption): boolean {
	const range = pastedRange(view);
	if (!range || !view.editable || range.option === option) return false;
	if (option === 'text' ? !range.payload.text : !range.payload.html) return false;
	const { doc } = view.state;
	const selection = TextSelection.between(doc.resolve(range.from), doc.resolve(range.to));
	// The selection carries no change of its own; closing the group keeps the swap one step.
	view.dispatch(closeHistory(view.state.tr.setSelection(selection)));
	return pastePayload(view, range.payload, option, range.targetStyle);
}

/** Withdraws the offer (Escape). */
export function dismissPasteOptions(view: EditorView): boolean {
	if (!pastedRange(view)) return false;
	view.dispatch(view.state.tr.setMeta(pasteOptionsKey, DISMISS));
	return true;
}
