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
	type WordPasteMode,
} from 'ooxml-core/docx';
import { Slice, type Node } from 'prosemirror-model';
import { Plugin, PluginKey } from 'prosemirror-state';
import { isSharedDocument, NotePartsStep } from 'ooxml-core/docx/ui';
import { PastedWordNotes } from './word-paste-notes';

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
		paragraphStyleId: (name, css) => styles.resolve('paragraph', name, css),
		characterStyleId: (name, css) => styles.resolve('character', name, css),
	});
}

export const wordPasteKey = new PluginKey('dveWordPaste');

/** Normalises pasted Word HTML for the body editor; `mode` is read at each paste. */
export function wordPastePlugin(
	model: () => DocumentModel,
	mode: () => WordPasteMode = () => 'source',
	pictures?: () => readonly (InlineImage | undefined)[] | undefined,
	allowDocumentParts = false,
): Plugin {
	let fromWord = false;
	let pending: { doc: Node; styles: WordPasteStyles; notes: PastedWordNotes } | undefined;
	return new Plugin({
		key: wordPasteKey,
		appendTransaction(transactions, oldState, next) {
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
			// The slice can merge into the destination paragraph and lose its first style.
			const used = new Set<string>();
			const references = new Set<string>();
			const from = oldState.selection.from;
			const to = next.selection.to;
			if (from > to) return null;
			next.doc.nodesBetween(from, to, (node) => {
				if (node.type.name === 'paragraph') used.add(node.attrs.style);
				if (node.type.name === 'noteReference')
					references.add(`${node.attrs.kind}:${node.attrs.id}`);
				for (const mark of node.marks)
					if (mark.type.name === 'characterStyle') used.add(mark.attrs.id);
			});
			const parts = staged.notes.insertedParts(references, used);
			const catalogs = staged.styles.insertedCatalogs(used);
			const tr = next.tr;
			if (parts) tr.step(new NotePartsStep(parts));
			if (catalogs) tr.setDocAttribute('styleCatalogs', catalogs);
			return tr.docChanged ? tr : null;
		},
		props: {
			transformPastedHTML: (html, view) => {
				pending = undefined;
				const target = model();
				const allowParts = allowDocumentParts && !target.protection?.enforced;
				const styles = new WordPasteStyles(styleCatalogsOf(target), allowParts);
				const notes = allowParts
					? new PastedWordNotes(
							view.state.doc,
							view.dom.ownerDocument,
							target,
							isSharedDocument(view.state),
						)
					: undefined;
				const normalized = wordHtmlForPaste(html, target, mode(), pictures?.(), styles, notes);
				if (notes && (styles.created.size || notes.size))
					pending = { doc: view.state.doc, styles, notes };
				fromWord = normalized !== null;
				return normalized ?? html;
			},
			transformPasted: (slice, view) => {
				const word = fromWord;
				fromWord = false;
				// Into an empty paragraph, Word's first pasted paragraph keeps its own list and
				// style: the slice starts with a whole paragraph instead of merging into it.
				const { $from, empty } = view.state.selection;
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
