/**
 * Pasting from Word: its clipboard HTML is normalised by the core reader before ProseMirror
 * parses it, so `mso-list` paragraphs paste as real lists (each pasted list gets a new
 * definition in the document's numbering), classes and headings as the document's own
 * paragraph styles, and Word-only run formatting as run properties. Other HTML passes through.
 */
import {
	createListDefinition,
	normalizeWordClipboardHtml,
	styleCatalogsOf,
	WordPasteStyles,
	type DocumentModel,
	type InlineImage,
	type StyleCatalogs,
	type WordPasteMode,
} from 'ooxml-core/docx';
import { Fragment, Slice, type Node } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	fieldClipboardSlice,
	isPasteOrDrop,
	isSharedDocument,
	NotePartsStep,
	pastedCommentsOf,
	readTablesOfHtml,
	withoutReferences,
	withReferences,
	type PastedReferences,
} from 'ooxml-core/docx/ui';
import {
	copiedParts,
	keptDrag,
	newRevisionIds,
	pasteTools,
	type CopiedParts,
} from './copied-parts';
import { knownLists } from './known-lists';
import { pasteBlocksInCell, settlePastedTables } from './pasted-tables';
import { addStylesOf, PastedWordNotes } from './word-paste-notes';

/** The id of the document's table style with this name, as Word finds it. */
function tableStyleNamed(name: string, { tableStyles }: DocumentModel): string | undefined {
	const wanted = name.toLowerCase();
	return Object.entries(tableStyles?.styles ?? {}).find(
		([, style]) => style.name?.toLowerCase() === wanted,
	)?.[0];
}

/** Word's HTML in the editor's terms, registering its lists in `model`; `null` when not Word's. */
export function wordHtmlForPaste(
	html: string,
	model: DocumentModel,
	mode: WordPasteMode = 'source',
	pictures?: readonly (InlineImage | undefined)[],
	styles = new WordPasteStyles(styleCatalogsOf(model), false),
	notes?: PastedWordNotes,
): string | null {
	return normalizeWordClipboardHtml(html, {
		mode,
		picture: (_source, index) => pictures?.[index],
		...(notes && { note: notes.add.bind(notes) }),
		numId: (list) => {
			try {
				const created = createListDefinition(model.numberingCatalog, list.levels);
				model.numberingCatalog = created.catalog;
				return created.numId;
			} catch {
				// A definition the model would reject pastes as plain paragraphs, never a broken list.
				return undefined;
			}
		},
		tableStyleId: (name) => tableStyleNamed(name, model),
		paragraphStyleId: (name, css) => styles.resolve('paragraph', name, css),
		characterStyleId: (name, css) => styles.resolve('character', name, css),
	});
}

export const wordPasteKey = new PluginKey('dveWordPaste');

/** Styles and notes a paste would add to the document, until the edit is accepted. */
export interface StagedParts {
	doc: Node;
	styles: WordPasteStyles;
	notes?: PastedWordNotes | undefined;
}

/** The staged catalogs and notes that `doc` really uses. */
function insertedParts(staged: StagedParts, doc: Node) {
	// The slice can merge into the destination paragraph and lose its first style.
	const used = new Set<string>();
	const references = new Set<string>();
	doc.descendants((node) => {
		if (node.type.name === 'paragraph') used.add(node.attrs.style);
		if (node.type.name === 'noteReference') references.add(`${node.attrs.kind}:${node.attrs.id}`);
		if (node.isInline && !node.isText)
			// The look of an object, and the text in a text box or shape.
			for (const value of Object.values(node.attrs))
				if (typeof value === 'string' && value.startsWith('{')) addStylesOf(value, used);
		for (const mark of node.marks) if (mark.type.name === 'characterStyle') used.add(mark.attrs.id);
	});
	const notes = staged.notes?.insertedParts(references, used);
	return { notes, catalogs: staged.styles.insertedCatalogs(used) };
}

/** What the text being pasted in `view` names, in this document's terms; undefined when unknown. */
export const pasteReferences = (view: EditorView): PastedReferences | undefined =>
	wordPasteKey.get(view.state)?.spec.references(view);

/**
 * `html` with only the kinds of the nodes that ProseMirror says are around what it holds: their
 * attributes are read by no parse rule, and only this page's own copies are known to be right.
 */
function withPlainContext(html: string): string {
	return html.replace(
		/(data-pm-slice\s*=\s*)(?:"([^"]*)"|'([^']*)'|[^\s>]+)/gi,
		(_all, name: string, double?: string, single?: string) => {
			const [, open, context] =
				/^(\d+ \d+(?: -\d+)? )(.*)$/s.exec((double ?? single ?? '').replaceAll('&quot;', '"')) ??
				[];
			let kinds: unknown[] = [];
			try {
				const read: unknown = JSON.parse(context ?? '[]');
				if (Array.isArray(read))
					kinds = read.slice(0, 32).map((each, at) => (at % 2 ? null : each));
			} catch {
				// Not one that this editor wrote.
			}
			const safe = kinds.every((kind) => kind === null || /^\w+$/.test(String(kind)));
			return `${name}'${open ?? '0 0 '}${safe ? JSON.stringify(kinds) : '[]'}'`;
		},
	);
}

/** The last pasted paragraph is the one it goes into: the text after it there keeps its look. */
function endingIn(slice: Slice, { $to }: EditorState['selection']): Slice {
	const { content, openStart, openEnd } = slice;
	const last = content.lastChild;
	const target = $to.parent;
	if (
		content.childCount < 2 ||
		!openEnd ||
		last?.type.name !== 'paragraph' ||
		target.type !== last.type ||
		$to.parentOffset === target.content.size
	)
		return slice;
	// Its ranges are placed by what follows the text, and the change of its end stays with it.
	const { id, bookmarkAnchors, bookmarks, permissions } = last.attrs;
	const own = { ...target.attrs, id, bookmarkAnchors, bookmarks, permissions };
	return new Slice(
		content.replaceChild(content.childCount - 1, last.type.create(own, last.content, last.marks)),
		openStart,
		openEnd,
	);
}

/** `slice`, which goes into `doc`, without the lists that are none there. */
export function withoutUnknownLists(slice: Slice, model: DocumentModel, doc: Node): Slice {
	const isKnown = knownLists(model, doc);
	const isForeign = ({ attrs }: Node) => !isKnown(attrs.numId);
	let found = false;
	slice.content.descendants((node) => void (found ||= isForeign(node)));
	if (!found) return slice;
	const own = (fragment: Fragment): Fragment => {
		const nodes: Node[] = [];
		fragment.forEach((node) => {
			const attrs = isForeign(node) ? { ...node.attrs, numId: null, ilvl: null } : node.attrs;
			nodes.push(node.isText ? node : node.type.create(attrs, own(node.content), node.marks));
		});
		return Fragment.from(nodes);
	};
	return new Slice(own(slice.content), slice.openStart, slice.openEnd);
}

/**
 * Normalises pasted Word HTML; `mode` is read at each paste. `documentParts` says where the styles
 * and notes of the copied text go: `true` keeps both in this editor's own document (the body), a
 * function receives the styles, just after the paste, for an editor of a header, footer or note
 * (Word has no notes there: the references are left out), `'notes'` adds no styles (a room, which
 * does not share them), and `false` adds neither.
 */
export function wordPastePlugin(
	model: () => DocumentModel,
	mode: () => WordPasteMode = () => 'source',
	pictures?: () => readonly (InlineImage | undefined)[] | undefined,
	documentParts: boolean | 'notes' | ((catalogs: StyleCatalogs) => void) = false,
): Plugin {
	let fromWord = false;
	let copiedHere = false;
	let pending: StagedParts | undefined;
	let from: CopiedParts | undefined;
	let known: PastedReferences | undefined;
	/** The text that is dropped is a copy of what is dragged (Ctrl, or Option on a Mac). */
	let dropsCopy = false;
	const story = typeof documentParts === 'function' ? documentParts : undefined;
	const stage = (view: EditorView): StagedParts => {
		const target = model();
		const allowParts = Boolean(documentParts) && !target.protection?.enforced;
		const { doc } = view.state;
		const styles = new WordPasteStyles(
			styleCatalogsOf(target),
			allowParts && documentParts !== 'notes',
		);
		const notes =
			allowParts && !story
				? new PastedWordNotes(doc, view.dom.ownerDocument, target, isSharedDocument(view.state))
				: undefined;
		known = undefined;
		// What an earlier paste, which was not made, would have brought.
		pastedCommentsOf(view.state)?.bring([]);
		for (const { spec } of view.state.plugins) spec.bringRanges?.(null);
		return (pending = { doc, styles, notes });
	};
	return new Plugin({
		key: wordPasteKey,
		/** For a drawing in the text too, whose own text names the same things. */
		references: (view: EditorView) => {
			if (known || !from || !pending) return known;
			return (known = pasteTools()?.referencesInto(view, from, pending, model(), Boolean(story)));
		},
		...(story && {
			view: () => ({
				update(view: EditorView, previous: EditorState) {
					const staged = pending;
					if (view.state.doc === previous.doc) return;
					pending = undefined;
					if (staged?.doc !== previous.doc) return;
					const { catalogs } = insertedParts(staged, view.state.doc);
					if (catalogs) story(catalogs);
				},
			}),
		}),
		appendTransaction(transactions, oldState, next) {
			if (story) return null;
			const staged = pending;
			pending = undefined;
			if (
				!staged ||
				staged.doc !== oldState.doc ||
				model().protection?.enforced ||
				oldState.doc.attrs.styleCatalogs !== next.doc.attrs.styleCatalogs ||
				oldState.doc.attrs.noteParts !== next.doc.attrs.noteParts ||
				!transactions.some((tr) => tr.docChanged && isPasteOrDrop(tr))
			)
				return null;
			const { notes, catalogs } = insertedParts(staged, next.doc);
			const tr = next.tr;
			if (notes) tr.step(new NotePartsStep(notes));
			if (catalogs) tr.setDocAttribute('styleCatalogs', catalogs);
			return tr.docChanged ? tr : null;
		},
		props: {
			handleDOMEvents: {
				drop: (view, event) => {
					const copies = view.someProp('dragCopies', (test) => test(event));
					dropsCopy =
						copies ?? (/Mac|iP(?:hone|ad)/.test(navigator.platform) ? event.altKey : event.ctrlKey);
					return false;
				},
			},
			handlePaste: (view, _event, slice) => pasteBlocksInCell(view, slice),
			transformPastedHTML: (html, view) => {
				copiedHere = html.includes('data-pm-slice');
				const { styles, notes } = stage(view);
				const normalized = wordHtmlForPaste(html, model(), mode(), pictures?.(), styles, notes);
				fromWord = normalized !== null;
				from = fromWord ? undefined : copiedParts(html, view);
				return (
					normalized ?? readTablesOfHtml(from && !from.foreign ? html : withPlainContext(html))
				);
			},
			transformPasted: (pasted, view, plain) => {
				const { state, dragging } = view;
				if (plain || (dragging && !dropsCopy)) return pasted;
				const ours = dragging ? keptDrag() : from;
				if (dragging) {
					stage(view);
					from = ours;
				}
				const references = pasteReferences(view);
				const { catalogs } = pending?.styles ?? { catalogs: {} };
				// Any page can write the markup of a field without markers.
				const trusted = ours ? pasted : fieldClipboardSlice(pasted);
				const named = references
					? withReferences(trusted, references)
					: withoutReferences(
							trusted,
							catalogs,
							(node) => pending?.notes?.has(node) === true,
							newRevisionIds(),
						);
				from = undefined;
				if (dragging) return named;
				const { $from, empty } = state.selection;
				const settled = settlePastedTables(
					withoutUnknownLists(named, model(), state.doc),
					model(),
					copiedHere,
					state.selection,
				);
				const slice = copiedHere ? endingIn(settled, state.selection) : settled;
				copiedHere = false;
				const whole = fromWord || (ours && slice.content.childCount > 1);
				fromWord = false;
				// Into an empty paragraph, Word's first pasted paragraph keeps its own list and
				// style: the slice starts with a whole paragraph instead of merging into it.
				const first = slice.content.firstChild;
				if (
					!whole ||
					!empty ||
					slice.openStart === 0 ||
					$from.parent.type.name !== 'paragraph' ||
					$from.parent.content.size !== 0 ||
					first?.type.name !== 'paragraph'
				)
					return slice;
				return new Slice(slice.content, 0, slice.openEnd);
			},
		},
	});
}
