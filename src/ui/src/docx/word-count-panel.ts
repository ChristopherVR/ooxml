import type { EditorView } from 'prosemirror-view';
import { countCharactersWithoutSpaces, countWords } from 'ooxml-core/docx/ui';
import { localeOf, translate, type EditorLocale } from './localization';
import { composedWithin } from '../composed';
import { hideFromTopLayer, placePopover, showInTopLayer } from '../ribbon/top-layer';

export interface DocumentCounts {
	words: number;
	charactersWithSpaces: number;
	charactersWithoutSpaces: number;
	paragraphs: number;
}

/** Counts the selection when there is one, else the whole document, as Word's Word Count does. */
export function documentCounts(view: EditorView, language?: string): DocumentCounts {
	const { from, to, empty } = view.state.selection;
	const text = empty
		? view.state.doc.textBetween(0, view.state.doc.content.size, '\n', ' ')
		: view.state.doc.textBetween(from, to, '\n', ' ');
	let paragraphs = 0;
	view.state.doc.nodesBetween(
		empty ? 0 : from,
		empty ? view.state.doc.content.size : to,
		(node) => {
			if (node.type.name === 'paragraph' && node.textContent.trim()) paragraphs++;
		},
	);
	return {
		words: countWords(text, language),
		charactersWithSpaces: [...text.replace(/\n/g, '')].length,
		charactersWithoutSpaces: countCharactersWithoutSpaces(text),
		paragraphs,
	};
}

let close: (() => void) | undefined;
let open: HTMLElement | undefined;

/** Closes the word count panel, if one is open (inside `scope`, when given). */
export function closeWordCount(scope?: Node): void {
	if (!scope || composedWithin(open, scope)) close?.();
}

/** Shows the counts beside the ribbon or status-bar control that opened them. */
export function showWordCount(
	anchor: HTMLElement,
	view: EditorView,
	locale: EditorLocale = localeOf(anchor),
	language?: string,
	root: Node = anchor.getRootNode(),
): void {
	close?.();
	const counts = documentCounts(view, language);
	const document = anchor.ownerDocument;
	const panel = document.createElement('div');
	panel.tabIndex = -1;
	panel.className = 'ribbon-popover dve-word-count';
	panel.setAttribute('role', 'dialog');
	panel.setAttribute('aria-label', translate(locale, 'Word count'));
	const number = new Intl.NumberFormat(locale);
	const rows: Array<[Parameters<typeof translate>[1], number]> = [
		['Words', counts.words],
		['Characters (no spaces)', counts.charactersWithoutSpaces],
		['Characters (with spaces)', counts.charactersWithSpaces],
		['Paragraphs', counts.paragraphs],
	];
	for (const [label, value] of rows) {
		const name = document.createElement('span');
		name.textContent = translate(locale, label);
		const amount = document.createElement('strong');
		amount.textContent = number.format(value);
		panel.append(name, amount);
	}
	const dismiss = document.createElement('button');
	dismiss.type = 'button';
	dismiss.className = 'dve-word-count-close';
	dismiss.textContent = translate(locale, 'Close');
	const closeAndRestore = () => {
		close?.();
		if (anchor.isConnected) anchor.focus({ preventScroll: true });
	};
	dismiss.addEventListener('click', closeAndRestore);
	panel.append(dismiss);
	(root instanceof ShadowRoot ? root : document.body).append(panel);
	showInTopLayer(panel);
	placePopover(panel, anchor.getBoundingClientRect());
	const outside = (event: Event) => {
		if (!event.composedPath().includes(panel)) close?.();
	};
	const escape = (event: KeyboardEvent) => {
		if (event.key !== 'Escape') return;
		event.preventDefault();
		closeAndRestore();
	};
	document.addEventListener('pointerdown', outside, true);
	document.addEventListener('keydown', escape, true);
	open = panel;
	close = () => {
		document.removeEventListener('pointerdown', outside, true);
		document.removeEventListener('keydown', escape, true);
		hideFromTopLayer(panel);
		panel.remove();
		close = open = undefined;
	};
	panel.focus({ preventScroll: true });
}
