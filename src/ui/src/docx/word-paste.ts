/**
 * Pasting from Word: its clipboard HTML is normalised by the core reader before ProseMirror
 * parses it, so `mso-list` paragraphs paste as real lists (each pasted list gets a new
 * definition in the document's numbering), classes and headings as the document's own
 * paragraph styles, and Word-only run formatting as run properties. Other HTML passes through.
 */
import {
	createListDefinition,
	normalizeWordClipboardHtml,
	readTablesOfHtml,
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
import { isSharedDocument, NotePartsStep } from 'ooxml-core/docx/ui';
import { knownLists } from './known-lists';
import { pasteBlocksInCell, settlePastedTables } from './pasted-tables';
import { PastedWordNotes } from './word-paste-notes';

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
interface StagedParts {
	doc: Node;
	styles: WordPasteStyles;
	notes?: PastedWordNotes | undefined;
}

/** The staged catalogs and notes the content between `from` and `to` of `doc` really uses. */
function insertedParts(staged: StagedParts, doc: Node, from: number, to: number) {
	// The slice can merge into the destination paragraph and lose its first style.
	const used = new Set<string>();
	const references = new Set<string>();
	doc.nodesBetween(from, to, (node) => {
		if (node.type.name === 'paragraph') used.add(node.attrs.style);
		if (node.type.name === 'noteReference') references.add(`${node.attrs.kind}:${node.attrs.id}`);
		for (const mark of node.marks) if (mark.type.name === 'characterStyle') used.add(mark.attrs.id);
	});
	const notes = staged.notes?.insertedParts(references, used);
	return { notes, catalogs: staged.styles.insertedCatalogs(used) };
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
 * (Word has no notes there, so theirs stay text), and `false` adds neither.
 */
export function wordPastePlugin(
	model: () => DocumentModel,
	mode: () => WordPasteMode = () => 'source',
	pictures?: () => readonly (InlineImage | undefined)[] | undefined,
	documentParts: boolean | ((catalogs: StyleCatalogs) => void) = false,
): Plugin {
	let fromWord = false;
	let copiedHere = false;
	let pending: StagedParts | undefined;
	const story = typeof documentParts === 'function' ? documentParts : undefined;
	return new Plugin({
		key: wordPasteKey,
		...(story && {
			view: () => ({
				update(view: EditorView, previous: EditorState) {
					const staged = pending;
					pending = undefined;
					if (!staged || staged.doc !== previous.doc || view.state.doc === previous.doc) return;
					const from = previous.selection.from;
					const to = view.state.selection.to;
					if (from > to) return;
					const { catalogs } = insertedParts(staged, view.state.doc, from, to);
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
				!transactions.some((tr) => tr.docChanged && tr.getMeta('uiEvent') === 'paste')
			)
				return null;
			const from = oldState.selection.from;
			const to = next.selection.to;
			if (from > to) return null;
			const { notes, catalogs } = insertedParts(staged, next.doc, from, to);
			const tr = next.tr;
			if (notes) tr.step(new NotePartsStep(notes));
			if (catalogs) tr.setDocAttribute('styleCatalogs', catalogs);
			return tr.docChanged ? tr : null;
		},
		props: {
			handlePaste: (view, _event, slice) => pasteBlocksInCell(view, slice),
			transformPastedHTML: (html, view) => {
				pending = undefined;
				copiedHere = html.includes('data-pm-slice');
				const target = model();
				const allowParts = Boolean(documentParts) && !target.protection?.enforced;
				const styles = new WordPasteStyles(styleCatalogsOf(target), allowParts);
				const notes =
					allowParts && !story
						? new PastedWordNotes(
								view.state.doc,
								view.dom.ownerDocument,
								target,
								isSharedDocument(view.state),
							)
						: undefined;
				const normalized = wordHtmlForPaste(html, target, mode(), pictures?.(), styles, notes);
				if (allowParts && (styles.created.size || notes?.size))
					pending = { doc: view.state.doc, styles, notes };
				fromWord = normalized !== null;
				return normalized ?? readTablesOfHtml(html);
			},
			transformPasted: (pasted, view) => {
				// What is dragged here stays in its list, also in one that only others know: the number is
				// that of the paragraph in this document.
				const { $from, empty } = view.state.selection;
				const slice = view.dragging
					? pasted
					: settlePastedTables(
							withoutUnknownLists(pasted, model(), view.state.doc),
							model(),
							copiedHere,
							view.state.selection,
						);
				copiedHere = false;
				const word = fromWord;
				fromWord = false;
				// Into an empty paragraph, Word's first pasted paragraph keeps its own list and
				// style: the slice starts with a whole paragraph instead of merging into it.
				const first = slice.content.firstChild;
				if (
					!word ||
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
