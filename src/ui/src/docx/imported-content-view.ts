// The content of `w:altChunk` parts on the editing surface: each is drawn where it stands by a
// read-only editor view of its own, inside a widget, so it looks like the text around it, is never
// part of the document being edited and cannot be saved into it.
import {
	importedContentPlaces,
	isImportedName,
	withImportedContent,
	type ImportedContent,
	type ImportedContentPlace,
} from 'ooxml-core/docx/layout';
import type { DocumentModel } from 'ooxml-core/docx';
import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { EditorState, Plugin, PluginKey } from 'prosemirror-state';
import { Decoration, DecorationSet, EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import { imageNodeView } from './image-media';
import { translate } from './localization';
import { modelToDoc } from './model-adapter';
import { paragraphStylesPlugin } from './paragraph-styles';
import { runStylesPlugin } from './run-styles';

const importedContentKey = new PluginKey<DecorationSet>('docx-imported-content');

function withoutCommentMarks<T>(value: T): T {
	if (Array.isArray(value)) return value.map(withoutCommentMarks) as T;
	if (!value || Object.getPrototypeOf(value) !== Object.prototype) return value;
	return Object.fromEntries(
		Object.entries(value)
			.filter(([key]) => key !== 'commentIds')
			.map(([key, item]) => [key, withoutCommentMarks(item)]),
	) as T;
}

/** A document of just this content, drawn with the styles, lists and theme of the whole one. */
function contentModel(model: DocumentModel, content: ImportedContent): DocumentModel {
	const { inCell: _cell, inBox: _box, story: _story, comments, ...shown } = content;
	// The Comments pane lists the document's own: a mark here would lead nowhere, also in a copy.
	if (comments) shown.blocks = withoutCommentMarks(shown.blocks);
	const { sections: _sections, comments: _comments, ...host } = model;
	return withImportedContent({ ...host, blocks: [], importedContent: [shown] });
}

/**
 * Copied or dragged content without what only this view has: block ids, notes, and the lists and
 * styles the document itself does not define. Its pictures are made the document's own when they
 * are pasted (`picture-copy.ts`).
 */
export function copiedImportedContent(slice: Slice, model: DocumentModel): Slice {
	const own = (fragment: Fragment): Fragment => {
		const nodes: ProseMirrorNode[] = [];
		fragment.forEach((node) => {
			if (node.type.name === 'noteReference') return;
			const marks = node.marks.filter(
				(mark) => mark.type.name !== 'characterStyle' || !isImportedName(String(mark.attrs.id)),
			);
			if (node.isText) {
				nodes.push(node.mark(marks));
				return;
			}
			const attrs: Record<string, unknown> = { ...node.attrs };
			if (typeof attrs.id === 'string') attrs.id = '';
			if (node.type.name === 'paragraph') {
				if (isImportedName(String(attrs.style))) attrs.style = '';
				if (attrs.numId && !model.numberingCatalog?.nums[String(attrs.numId)]) {
					attrs.numId = null;
					attrs.ilvl = null;
				}
			}
			nodes.push(node.type.create(attrs, own(node.content), marks));
		});
		return Fragment.from(nodes);
	};
	return new Slice(own(slice.content), slice.openStart, slice.openEnd);
}

const views = new WeakMap<Node, EditorView>();

function contentElement(core: EditorCore, content: ImportedContent): HTMLElement {
	const element = document.createElement('div');
	element.className = 'dve-imported-content';
	element.contentEditable = 'false';
	element.setAttribute('role', 'group');
	element.setAttribute('aria-label', translate(core.locale, 'Imported content (read-only)'));
	const model = contentModel(core.model, content);
	const view = new EditorView(element, {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [
				// A picture's own handles work on any view: nothing may change this one.
				new Plugin({
					filterTransaction: (transaction) => !transaction.docChanged,
					props: { transformCopied: (slice) => copiedImportedContent(slice, core.model) },
				}),
				core.inserts.pictureCopy(true),
				runStylesPlugin(() => model),
				paragraphStylesPlugin(
					() => model,
					() => 'all',
					(partName, contentType) => core.imageMedia.urlFor(partName, contentType),
				),
			],
		}),
		editable: () => false,
		nodeViews: {
			image: imageNodeView(core.imageMedia, {
				theme: () => model.theme,
				model: () => model,
				locale: () => core.locale,
			}),
		},
		// The file chose these links: one opens only from Print Layout or the document's own text.
		handleDOMEvents: {
			click: (_view, event) => {
				if (event.target instanceof Element && event.target.closest('a')) event.preventDefault();
				return false;
			},
		},
	});
	views.set(element, view);
	return element;
}

function places(
	doc: ProseMirrorNode,
	contents: readonly ImportedContent[],
): { position: number; place: ImportedContentPlace }[] {
	const spans = new Map<string, { from: number; to: number }>();
	const body: string[] = [];
	doc.descendants((node, position, parent) => {
		const { id } = node.attrs;
		if (typeof id === 'string' && id && !spans.has(id)) {
			spans.set(id, { from: position, to: position + node.nodeSize });
			if (parent === doc) body.push(id);
		}
		return !node.isTextblock;
	});
	return importedContentPlaces(contents, new Set(spans.keys()), body).map((place) => {
		const span = place.block === undefined ? undefined : spans.get(place.block);
		return { place, position: span ? (place.after ? span.to : span.from) : doc.content.size };
	});
}

function decorations(core: EditorCore, doc: ProseMirrorNode): DecorationSet {
	const contents = core.model.importedContent;
	// Not that of a header or note: text pasted from one can bring its paragraph's id to the body.
	const inBody = contents?.filter(({ story }) => story === undefined);
	if (!contents || !inBody?.length) return DecorationSet.empty;
	return DecorationSet.create(
		doc,
		places(doc, inBody).map(({ position, place: { content } }) =>
			Decoration.widget(position, () => contentElement(core, content), {
				// Before a caret at the start of the next block; the file's order among themselves.
				side: contents.indexOf(content) - contents.length,
				key: `imported-content-${contents.indexOf(content)}`,
				ignoreSelection: true,
				stopEvent: () => true,
				destroy: (element) => {
					views.get(element)?.destroy();
					views.delete(element);
				},
			}),
		),
	);
}

/**
 * Draws the `w:altChunk` content of the body in place; that of headers, footers, notes and text boxes
 * shows in Print Layout. Nothing for a document without any.
 */
export function importedContentPlugin(core: EditorCore): Plugin<DecorationSet> {
	return new Plugin<DecorationSet>({
		key: importedContentKey,
		state: {
			init: (_, state) => decorations(core, state.doc),
			apply: (transaction, set, _old, state) =>
				transaction.docChanged ? decorations(core, state.doc) : set,
		},
		props: { decorations: (state) => importedContentKey.getState(state) },
	});
}
