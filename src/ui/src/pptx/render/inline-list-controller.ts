import { INLINE_EDITOR_SELECTOR } from './context-menu-target';
import { followComposition } from './inline-composition';
import { followInlineListDeletions } from './inline-list-deletion';
import { reconcileInlineListFormatting } from './inline-list-format';
import { inlineListPresentationCss } from './inline-list-presentation';
import { inlineListSession } from './inline-list-seed';
import { readInlineListSelection } from './inline-list-selection';
import type { InlineListSelectionResult } from './inline-list-selection';
import { readInlineListSnapshot } from './inline-list-snapshot';
import { applyInlineListTabIndent } from './inline-list-tab';
import type { InlineListReadResult, InlineListSeed } from './inline-list-types';
import { insertInlineEditorText } from './inline-rich-paste';
import { readEditableText } from './inline-text-extract';
import { resolveAutoFitFontScale } from './text-style-helpers';

export interface InlineListControllerOptions {
	onRead?: (result: InlineListReadResult) => void;
	/** Observe successful explicit formatting before its caller writes the model. */
	onFormat?: (snapshot: import('./inline-list-types').InlineTextEditSnapshot) => void;
	/** A local Tab format has no native input event for a connected editor to observe. */
	onIndent?: () => void;
	/** Includes descriptor identity, not just the selected element ID. */
	isCurrent?: () => boolean;
}

export interface InlineListController {
	read(): InlineListReadResult;
	format(snapshot: import('./inline-list-types').InlineTextEditSnapshot): InlineListReadResult;
	readSelection(selection?: Selection | null): InlineListSelectionResult;
	refresh(): InlineListReadResult;
	dispose(): void;
}

const active = new WeakMap<HTMLElement, InlineListController>();
const tabHandlers = new WeakMap<HTMLElement, (shiftKey: boolean) => boolean>();
let nextScope = 0;

/** Outcome of {@link handleInlineEditorTab}. */
export type InlineEditorTabOutcome = 'indent' | 'tab' | 'suppress';

/**
 * Handle Tab / Shift+Tab inside any binding's inline text editor.
 *
 * When an active inline list session owns the editor/selection and the caret is
 * at the start of a bulleted/numbered paragraph (or a multi-paragraph selection
 * covers bulleted paragraphs for Tab; anywhere in a bulleted paragraph for
 * Shift+Tab), demote or promote the paragraph list level (`0..8`) and return
 * `'indent'`. Otherwise Tab inserts a `\t` character (`'tab'`) and Shift+Tab
 * keeps the caret in the text box (`'suppress'`).
 */
export function handleInlineEditorTab(
	editor: HTMLElement | null | undefined,
	shiftKey: boolean,
): InlineEditorTabOutcome {
	const doc = editor?.ownerDocument ?? (typeof document === 'undefined' ? null : document);
	const selection = doc?.defaultView?.getSelection() ?? null;
	let handler = editor ? tabHandlers.get(editor) : undefined;
	if (!handler && selection) {
		for (const endpoint of [selection.anchorNode, selection.focusNode]) {
			let node: Node | null | undefined = endpoint;
			while (node) {
				const candidate = tabHandlers.get(node as HTMLElement);
				if (candidate && (!editor || editor.contains(node))) {
					handler = candidate;
					break;
				}
				if (node === editor) {
					break;
				}
				node = node.parentNode;
			}
			if (handler) {
				break;
			}
		}
	}
	if (handler?.(shiftKey)) {
		return 'indent';
	}
	if (shiftKey) {
		return 'suppress';
	}
	if (doc) {
		insertInlineEditorText(doc, '\t');
	}
	return 'tab';
}

/** Whether the text of element `id` is being typed in an open list editor. */
export function isInlineListOpenFor(id: string): boolean {
	const surface =
		typeof document === 'undefined'
			? null
			: document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	const inner = surface?.firstElementChild as HTMLElement | null | undefined;
	const controller = surface && (active.get(surface) ?? (inner ? active.get(inner) : undefined));
	const read = controller?.read();
	return read?.kind === 'supported' && read.snapshot.elementId === id;
}

/** Undefined means the selection is not owned by a mounted list session. */
export function getActiveInlineListSelection(
	selection: Selection | null = typeof window === 'undefined' ? null : window.getSelection(),
): InlineListSelectionResult | undefined {
	for (const endpoint of [selection?.anchorNode, selection?.focusNode]) {
		let node: Node | null | undefined = endpoint;
		while (node) {
			const controller = active.get(node as HTMLElement);
			if (controller) {
				return controller.readSelection(selection);
			}
			node = node.parentNode;
		}
	}
	return undefined;
}

/** Selection-scoped convenience; toolbar adapters can retain their own controller instead. */
export function applyActiveInlineListFormatting(
	snapshot: import('./inline-list-types').InlineTextEditSnapshot,
	selection: Selection | null = typeof window === 'undefined' ? null : window.getSelection(),
): InlineListReadResult | undefined {
	for (const endpoint of [selection?.anchorNode, selection?.focusNode]) {
		let node: Node | null | undefined = endpoint;
		while (node) {
			const controller = active.get(node as HTMLElement);
			if (controller) {
				return controller.format(snapshot);
			}
			node = node.parentNode;
		}
	}
	return undefined;
}

/** Attach after initial descriptor bindings. Does not seed or rewrite editable children. */
export function attachInlineListController(
	root: HTMLElement,
	seed: InlineListSeed,
	options: InlineListControllerOptions = {},
): InlineListController {
	active.get(root)?.dispose();
	const previousScope = root.getAttribute('data-pptx-list-session');
	const scope = `list-${++nextScope}`;
	root.setAttribute('data-pptx-list-session', scope);
	const sheet = root.ownerDocument.createElement('style');
	sheet.dataset.pptxListPresentation = scope;
	const tree = root.getRootNode();
	if (tree.nodeType === 11) {
		tree.appendChild(sheet);
	} else {
		root.ownerDocument.head.append(sheet);
	}
	let disposed = false;
	// The browser sends composition events to the editable element, which can be around `root`.
	const host = root.closest<HTMLElement>(INLINE_EDITOR_SELECTOR) ?? root;
	let composing = false;
	const fallback = (reason: string): InlineListReadResult => ({
		kind: 'unsupported',
		reason,
		text: readEditableText(root),
	});
	const isCurrent = () =>
		!disposed && active.get(root) === controller && (options.isCurrent?.() ?? true);
	function read(): InlineListReadResult {
		if (!isCurrent()) {
			return fallback('inactive-session');
		}
		if (composing) {
			return fallback('composition-active');
		}
		return readInlineListSnapshot(seed, root);
	}
	function readSelection(selection?: Selection | null): InlineListSelectionResult {
		if (!isCurrent() || composing) {
			return { kind: 'unsupported', reason: composing ? 'composition-active' : 'inactive-session' };
		}
		return readInlineListSelection(seed, root, selection);
	}
	function format(
		snapshot: import('./inline-list-types').InlineTextEditSnapshot,
	): InlineListReadResult {
		if (!isCurrent() || composing) {
			return read();
		}
		const result = reconcileInlineListFormatting(seed, root, snapshot);
		if (result.kind === 'supported') {
			const current = refresh();
			if (current.kind === 'supported') {
				options.onFormat?.(snapshot);
			}
			return current;
		}
		return result;
	}
	function refresh(): InlineListReadResult {
		const result = read();
		if (!disposed && !composing) {
			const element = inlineListSession(seed)?.element;
			const fontScale = resolveAutoFitFontScale(
				element && 'textStyle' in element ? element.textStyle : undefined,
			);
			sheet.textContent =
				result.kind === 'supported'
					? inlineListPresentationCss(
							root.ownerDocument,
							scope,
							result.paragraphs,
							result.snapshot.textSegments ?? [],
							fontScale,
						)
					: inlineListPresentationCss(root.ownerDocument, scope, [], []);
		}
		if (isCurrent()) {
			options.onRead?.(result);
		}
		return result;
	}
	const startComposition = () => {
		composing = true;
		options.onRead?.(read());
	};
	const endComposition = () => {
		composing = false;
		refresh();
	};
	function handleTab(shiftKey: boolean): boolean {
		if (!isCurrent() || composing) {
			return false;
		}
		const selected = readSelection(root.ownerDocument.defaultView?.getSelection() ?? null);
		if (selected.kind !== 'supported' || !selected.bodyRange || !selected.snapshot.textSegments) {
			return false;
		}
		const element = inlineListSession(seed)?.element;
		const result = applyInlineListTabIndent(
			selected.snapshot.textSegments,
			selected.bodyRange,
			shiftKey ? 'promote' : 'demote',
			element && 'textStyle' in element ? element.textStyle : undefined,
		);
		if (!result.handled) {
			return false;
		}
		if (result.changed) {
			const reconciled = reconcileInlineListFormatting(seed, root, {
				...selected.snapshot,
				textSegments: result.textSegments,
			});
			if (reconciled.kind === 'supported' && refresh().kind === 'supported') {
				options.onIndent?.();
			}
		}
		return true;
	}
	function dispose() {
		if (disposed) {
			return;
		}
		disposed = true;
		unfollowDeletions();
		root.removeEventListener('input', refresh);
		host.removeEventListener('compositionstart', startComposition);
		host.removeEventListener('compositionend', endComposition);
		sheet.remove();
		if (active.get(root) === controller) {
			active.delete(root);
			tabHandlers.delete(root);
			if (previousScope === null) {
				root.removeAttribute('data-pptx-list-session');
			} else {
				root.setAttribute('data-pptx-list-session', previousScope);
			}
		}
	}
	const controller = { read, readSelection, format, refresh, dispose };
	active.set(root, controller);
	tabHandlers.set(root, handleTab);
	const unfollowDeletions = followInlineListDeletions(seed, root, host);
	root.addEventListener('input', refresh);
	host.addEventListener('compositionstart', startComposition);
	host.addEventListener('compositionend', endComposition);
	followComposition(host);
	refresh();
	return controller;
}
