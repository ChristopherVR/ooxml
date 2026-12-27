import { EditorState, NodeSelection, type Plugin, type Transaction } from 'prosemirror-state';
import { EditorView, type EditorProps } from 'prosemirror-view';
import type { Node as DocumentNode } from 'prosemirror-model';
import { history } from 'prosemirror-history';
import { keymap } from 'prosemirror-keymap';
import {
	createDocument,
	type Block,
	type DocumentModel,
	type HeaderFooterContent,
	type ReviewDisplayMode,
	type StyleCatalogs,
} from 'ooxml-core/docx';
import {
	CARRIES_ANCHORS_META,
	cellTextSelectionPlugin,
	pastedFieldsPlugin,
	positionalTabInputPlugin,
	staleTextblocks,
} from 'ooxml-core/docx/ui';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { REMOTE_TRANSACTION_META } from './track-changes-mode';
import { assignMissingParagraphIds, docToModel, modelToDoc } from './model-adapter';
import { editorKeymap } from './editor-commands';
import { focusView } from './focus-view';
import { keyboardCaretPlugin } from './keyboard-caret';
import { renderStoryPreview } from './story-render';
import type { PictureSource } from './picture-paint';
import { translateUiText } from './localization';
import { wordPastePlugin } from './word-paste';
import { paragraphDropPlugin } from './paragraph-drop';
import { PasteController, pasteOptionsPlugin } from './paste-options';

export type HeaderFooterSlotName = 'default' | 'first' | 'even';

/** Picture support for in-place editors: node views, and a hook to finish previews after closing. */
export interface InlineEditorOptions {
	/** Owner document formatting for the preview after this editor closes. */
	contextModel?(): DocumentModel;
	/** Takes the styles a paste from Word brings, right before the `change` that uses them. */
	addStyles?(catalogs: StyleCatalogs): void;
	reviewDisplayMode?(): ReviewDisplayMode;
	/** Pictures of the preview shown after this editor closes, through the editor's media cache. */
	pictureUrl?: PictureSource;
	nodeViews?: EditorProps['nodeViews'];
	/** Extra plugins, e.g. the editor's Ctrl+K link shortcut. */
	plugins?: Plugin[];
	/** Reports the editor becoming the ribbon's target, and closing. */
	activate?(view: EditorView): void;
	/** The caret or selection moved without an edit, so the ribbon can follow it. */
	selectionChanged?(): void;
	deactivate?(view: EditorView): void;
	/** Focus moving into these (the ribbon, dialogs) keeps the editor open. */
	keepOpenWithin?(): (Element | undefined)[];
	/** Header/footer editors share the body document's undo stack. Notes may keep local history. */
	history?(key: 'undo' | 'redo'): boolean;
	/** `show` puts a co-author's content in the open editor, without storing it again. */
	registerClose?(close: () => void, show: (blocks: Block[]) => void): void;
}

export interface HeaderFooterEditingOptions {
	editor?: InlineEditorOptions;
	/** The content currently shown in `slot`, if any. */
	content(slot: HeaderFooterSlotName): HeaderFooterContent | undefined;
	/** Called with the slot's new blocks after every edit. */
	change(slot: HeaderFooterSlotName, blocks: Block[]): void;
	/** Header/footer editing is off in Viewing mode and where protection locks them. */
	editable(blocks: readonly Block[]): boolean;
}

/**
 * Offers the double-click in a tooltip only while it edits. Viewing mode and protection can change
 * without a new preview, so it is decided again whenever the pointer arrives.
 */
export function hintEditing(root: HTMLElement, element: HTMLElement, canEdit: () => boolean): void {
	const update = () => {
		if (canEdit()) element.title = translateUiText(root, 'Double-click to edit');
		else element.removeAttribute('title');
	};
	update();
	element.addEventListener('pointerenter', update);
}

/**
 * Word-style header/footer editing on the continuous surface: double-click a header or footer
 * slot to edit it in place; Escape or moving focus elsewhere returns to the read-only preview.
 */
export function attachHeaderFooterEditing(
	root: HTMLElement,
	options: HeaderFooterEditingOptions,
): void {
	for (const slot of root.querySelectorAll<HTMLElement>('.dve-header-footer-slot')) {
		const name = slot.dataset.slot as HeaderFooterSlotName | undefined;
		const body = slot.querySelector<HTMLElement>('.dve-header-footer-body');
		if (!name || !body) continue;
		hintEditing(root, slot, () => {
			const content = options.content(name);
			return !!content && options.editable(content.blocks);
		});
		slot.addEventListener('dblclick', () => {
			if (slot.classList.contains('dve-header-footer-editing')) return;
			const content = options.content(name);
			if (content && options.editable(content.blocks))
				openEditor(slot, body, name, content, options);
		});
	}
}

/** Changes only what differs from `next`, so that the caret and the text around it stay. */
function contentStep(state: EditorState, next: DocumentNode): Transaction | undefined {
	const start = state.doc.content.findDiffStart(next.content);
	const end = state.doc.content.findDiffEnd(next.content);
	if (start === null || !end) return undefined;
	const overlap = Math.max(0, start - Math.min(end.a, end.b));
	let tr = state.tr;
	try {
		tr.replace(start, end.a + overlap, next.slice(start, end.b + overlap));
	} catch {
		tr = state.tr;
	}
	if (!tr.doc.content.eq(next.content))
		tr = state.tr.replaceWith(0, state.doc.content.size, next.content);
	return tr
		.setMeta(REMOTE_TRANSACTION_META, true)
		.setMeta(CARRIES_ANCHORS_META, staleTextblocks(next, BOOKMARK_ANCHORS))
		.setMeta('addToHistory', false);
}

/**
 * Replaces `body` with an in-place editor for `blocks` (same schema, history and formatting keys as
 * the main editor). Escape or moving focus elsewhere closes it and re-renders a read-only preview.
 */
export function openBlocksEditor(
	container: HTMLElement,
	body: HTMLElement,
	blocks: Block[],
	change: (blocks: Block[]) => void,
	options: InlineEditorOptions = {},
): void {
	let model = { ...createDocument(), blocks: structuredClone(blocks) };
	const paste = new PasteController();
	const host = document.createElement('div');
	host.className = 'dve-header-footer-editor';
	body.replaceChildren(host);
	container.classList.add('dve-header-footer-editing');
	const view: EditorView = new EditorView(host, {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [
				history(),
				keyboardCaretPlugin(),
				cellTextSelectionPlugin(),
				paragraphDropPlugin(),
				wordPastePlugin(
					() => options.contextModel?.() ?? model,
					() => (paste.option === 'merge' ? 'merge' : 'source'),
					() => paste.payload?.pictures,
					options.addStyles,
				),
				pasteOptionsPlugin(paste),
				pastedFieldsPlugin(),
				...(options.history
					? [
							keymap({
								'Mod-z': () => options.history!('undo'),
								'Mod-y': () => options.history!('redo'),
								'Mod-Shift-z': () => options.history!('redo'),
							}),
						]
					: []),
				...(options.plugins ?? []),
				positionalTabInputPlugin(),
				editorKeymap(() => undefined),
			],
		}),
		...(options.nodeViews ? { nodeViews: options.nodeViews } : {}),
		dispatchTransaction(transaction: Transaction) {
			const applied = view.state.apply(transaction);
			const repaired = assignMissingParagraphIds(applied);
			view.updateState(repaired ? applied.apply(repaired) : applied);
			if (!transaction.docChanged) {
				if (transaction.selectionSet || transaction.storedMarksSet) options.selectionChanged?.();
				return;
			}
			if (transaction.getMeta(REMOTE_TRANSACTION_META)) return;
			model = docToModel(view.state.doc, model);
			change(structuredClone(model.blocks));
		},
	});
	// Focus can reach the main text from the ribbon or a menu that kept this editor open.
	const root = host.getRootNode();
	const elsewhere = ({ target }: Event) => {
		if (target instanceof Element && target.matches('.ProseMirror') && !host.contains(target))
			close();
	};
	const close = () => {
		if (!container.classList.contains('dve-header-footer-editing')) return;
		root.removeEventListener('focusin', elsewhere);
		container.classList.remove('dve-header-footer-editing');
		options.deactivate?.(view);
		view.destroy();
		body.replaceChildren(
			renderStoryPreview(
				model.blocks,
				options.contextModel?.(),
				options.reviewDisplayMode?.(),
				options.pictureUrl,
			),
		);
	};
	host.addEventListener('keydown', (event) => {
		if (event.key === 'Escape') close();
	});
	host.addEventListener('focusout', (event) => {
		const next = event.relatedTarget as Node | null;
		const keepOpen = (options.keepOpenWithin?.() ?? []).some((element) => element?.contains(next));
		if (!host.contains(next) && !keepOpen) close();
	});
	root.addEventListener('focusin', elsewhere);
	options.activate?.(view);
	options.registerClose?.(close, (shown) => {
		model = { ...model, blocks: structuredClone(shown) };
		const { selection } = view.state;
		const tr = contentStep(view.state, modelToDoc(model));
		if (!tr) return;
		// A selected picture that the change redraws stays selected.
		const at = tr.mapping.map(selection.from, -1);
		if (selection instanceof NodeSelection && tr.doc.nodeAt(at)?.type.name === 'image')
			tr.setSelection(NodeSelection.create(tr.doc, at));
		view.dispatch(tr);
	});
	focusView(view);
}

function openEditor(
	slot: HTMLElement,
	body: HTMLElement,
	name: HeaderFooterSlotName,
	content: HeaderFooterContent,
	options: HeaderFooterEditingOptions,
): void {
	openBlocksEditor(
		slot,
		body,
		content.blocks,
		(blocks) => options.change(name, blocks),
		options.editor,
	);
}
