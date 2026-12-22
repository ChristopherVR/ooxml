// What a copy of a building block must know of the document it goes into, and the check of what it
// brings: an entry is content of a file, so its fields are held to the same rule as a paste.
import {
	copyGlossaryBlocks,
	createDocument,
	modelBookmarkNames,
	type Block,
	type DocumentModel,
	type GlossaryCopyOptions,
	type GlossaryEntry,
} from 'ooxml-core/docx';
import { pastedFieldSlice } from 'ooxml-core/docx/ui';
import { Slice, type Fragment } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { docToModel, modelToDoc } from './model-adapter';

/** `content` without the fields that reach outside the document: their result stays as text. */
export const withoutOutsideFields = (content: Fragment): Fragment =>
	pastedFieldSlice(new Slice(content, 0, 0)).content;

/** {@link withoutOutsideFields} for a note or a text box, which is not in the editor's document. */
function checkStory(blocks: Block[]): Block[] {
	const model = { ...createDocument(), blocks };
	const doc = modelToDoc(model);
	const content = withoutOutsideFields(doc.content);
	return content.eq(doc.content) ? blocks : docToModel(doc.copy(content), model).blocks;
}

/** The options for a copy that goes into `view`; `asText` when only the text of a paragraph does. */
export function entryCopyOptions(
	view: EditorView,
	model: DocumentModel,
	asText: boolean,
): GlossaryCopyOptions {
	const usedBookmarks = modelBookmarkNames(model);
	const add = (name: string) => usedBookmarks.add(name.toLowerCase());
	// The view can be ahead of the model.
	view.state.doc.descendants((node) => {
		if (node.type.name !== 'paragraph') return true;
		(node.attrs.bookmarks as string[] | null)?.forEach(add);
		(node.attrs[BOOKMARK_ANCHORS] as { name: string }[] | null)?.forEach(({ name }) => add(name));
		return false;
	});
	return { usedBookmarks, asText, checkStory };
}

/** A copy of the entry as listed, without what its part of a file keeps beside it. */
export function copyListedEntry(
	entry: GlossaryEntry,
	prefix: string,
	model: DocumentModel,
	options: GlossaryCopyOptions,
): { blocks: Block[]; partial: boolean } {
	// An entry made in this document since it was opened names this document's lists.
	const keepLists = !entry.loaded && model.glossary?.includes(entry) === true;
	const { blocks, partial } = copyGlossaryBlocks(entry.blocks, prefix, { ...options, keepLists });
	return { blocks, partial: partial || entry.partial === true };
}
