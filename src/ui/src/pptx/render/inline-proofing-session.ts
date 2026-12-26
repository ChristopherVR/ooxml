/**
 * Checks the text box being edited with the host's services and paints what they find. Loaded by
 * `inline-proofing` once a host asks for it; what is asked, and when, is decided in
 * `ooxml-core/proofing`. The marks are CSS custom highlights: the text itself never changes, so
 * nothing of them can be saved, copied or undone.
 *
 * @module render/inline-proofing-session
 */
import {
	createProofingChecker,
	type ProofingChecker,
	type ProofingMark,
} from 'ooxml-core/proofing';
import { alertDialog } from '../../dialog/message-dialogs';
import type { ProofingProviders } from 'ooxml-core/embedding';
import type { OfficeMenuState } from '../../menu/menu-model';
import { findingMenu } from '../../proofing/finding-menu';
import { proofingText } from '../../proofing/proofing-strings';
import { definePptxContextMenu } from '../web-components/office-aliases';
import type { InlineEditorTools, InlineProofingOptions } from './inline-proofing';
import css from './inline-proofing-marks.css?raw';
import { inlineCheckers } from './inline-proofing-owners';
import { readInlineText, type InlineText } from './inline-proofing-text';

const HIGHLIGHTS = { spelling: 'ooxml-spelling-mark', grammar: 'ooxml-grammar-mark' } as const;

/**
 * Whether the browser can draw the marks without adding elements to the text; one that cannot keeps
 * its own check. Firefox 140 to 145 has highlights and even computes their underline, but leaves it
 * out (bugzil.la/1845446), so only its version tells.
 */
function paints(): boolean {
	const firefox = /Firefox\/(\d+)/.exec(navigator.userAgent)?.[1];
	return (
		typeof Highlight === 'function' &&
		typeof CSS !== 'undefined' &&
		'highlights' in CSS &&
		!(Number(firefox) < 146)
	);
}

/** Whether the text may go to the host's services now: the host and the reader both want it. */
function checksInlineText(options: InlineProofingOptions): boolean {
	const { asYouType, spelling, grammar } = options.getProviders();
	return Boolean(
		asYouType && (spelling || grammar) && options.getOptions()?.checkSpellingAsYouType,
	);
}

/** The text editor of a shape; table cells have an editor of their own. */
const EDITOR = '[data-inline-editor][contenteditable="true"]:not([data-table-cell-editor])';

interface Painted {
	readonly mark: ProofingMark;
	readonly range: Range;
}

/** One stylesheet for each document or shadow root that has shown marks. */
const styled = new WeakSet<Node>();
function addStyles(editor: HTMLElement): void {
	const root = editor.getRootNode() as Document | ShadowRoot;
	if (styled.has(root)) return;
	styled.add(root);
	const style = editor.ownerDocument.createElement('style');
	style.dataset.pptxProofingMarks = '';
	style.textContent = css;
	(root instanceof ShadowRoot ? root : root.head).append(style);
}

function highlight(kind: ProofingMark['kind']): Highlight {
	const name = HIGHLIGHTS[kind];
	let found = CSS.highlights.get(name);
	if (!found) CSS.highlights.set(name, (found = new Highlight()));
	return found;
}

class InlineProofingSession {
	#checker: ProofingChecker | undefined;
	#document: unknown;
	#providers: ProofingProviders = {};
	#editor: HTMLElement | undefined;
	#text: InlineText | undefined;
	#painted: Painted[] = [];
	/** Where the caret was after the last keystroke: the word there is not finished yet. */
	#typedAt: number | undefined;
	#composing = false;
	#frame = 0;
	#listeners: AbortController | undefined;
	#menu: HTMLElement | undefined;
	#status: HTMLElement | undefined;

	constructor(
		private readonly root: HTMLElement,
		private readonly options: InlineProofingOptions,
		private readonly tools: InlineEditorTools,
	) {}

	open(editor: HTMLElement): void {
		if (this.#editor === editor) return;
		this.#leave();
		this.#start();
		this.#editor = editor;
		addStyles(editor);
		this.#listen(editor);
		this.#quiet();
		this.#checker?.update();
		this.#drawSoon();
	}

	/** The viewer closed. */
	close(): void {
		this.#leave();
		this.#checker = undefined;
		this.#status?.remove();
	}

	/** The checker of the open presentation, for the Spelling dialog too. */
	checker(): ProofingChecker | undefined {
		if (!paints() || !checksInlineText(this.options)) return undefined;
		this.#start();
		return this.#checker;
	}

	/** The services this checker asks are still the host's, and the presentation is the same. */
	get #current(): boolean {
		const now = this.options.getProviders();
		return (
			this.#checker !== undefined &&
			this.#document === this.options.getDocument() &&
			(['spelling', 'grammar', 'language'] as const).every(
				(key) => now[key] === this.#providers[key],
			)
		);
	}

	#start(): void {
		if (this.#current) return;
		const providers = this.options.getProviders();
		const open = this.options.getDocument();
		const before = this.#document === open ? this.#checker?.ignoredWords : undefined;
		this.#checker?.stop();
		this.#providers = providers;
		this.#document = open;
		this.#checker = createProofingChecker({
			providers,
			language: providers.language ?? this.#locale,
			// A service the host has taken back gets nothing more.
			paragraphs: () => (this.#current && this.#read()?.paragraphs) || [],
			typing: () => {
				const at = this.#typedAt;
				if (at === undefined) return undefined;
				const before = this.#text?.paragraphs.filter(
					({ stretches }) => stretches[0] && stretches[0].at <= at,
				);
				const paragraph = before?.at(-1);
				return paragraph && { paragraph: paragraph.id, at };
			},
			composing: () => this.#composing,
			hidden: () => ({ spelling: this.options.getOptions()?.hideSpellingErrors }),
			checks: (word) => !this.options.getOptions()?.ignoreWordsWithNumbers || !/\p{N}/u.test(word),
			changed: () => this.#drawSoon(),
		});
		for (const word of before ?? []) this.#checker.ignoredWords.add(word);
	}

	/** The browser would mark the same words again, unless only grammar is checked. */
	#quiet(): void {
		if (this.#editor?.spellcheck && this.#providers.spelling) this.#editor.spellcheck = false;
	}

	get #locale(): string {
		return this.options.translate('pptx.addIns.manifestLocale');
	}

	/** The text as it is now; nothing once the editor closed or the check was turned off. */
	#read(): InlineText | undefined {
		const editor = this.#editor;
		const element = this.options.getEditingElement();
		if (!editor?.isConnected || !element || !checksInlineText(this.options)) return undefined;
		return (this.#text = readInlineText(this.tools, editor, element, this.#text));
	}

	#listen(editor: HTMLElement): void {
		const doc = editor.ownerDocument;
		this.#listeners = new AbortController();
		const { signal } = this.#listeners;
		const observer = new MutationObserver((records) => {
			if (!checksInlineText(this.options)) return this.#leave();
			// The viewer wrote its own switch to the element again.
			this.#quiet();
			if (records.every(({ type }) => type === 'attributes')) return;
			this.#checker?.update();
			this.#drawSoon();
		});
		observer.observe(editor, {
			attributes: true,
			attributeFilter: ['spellcheck'],
			characterData: true,
			childList: true,
			subtree: true,
		});
		signal.addEventListener('abort', () => observer.disconnect());
		editor.addEventListener(
			'input',
			() => {
				this.#read();
				this.#typedAt = this.#caret();
			},
			{ signal },
		);
		for (const type of ['compositionstart', 'compositionend'])
			editor.addEventListener(
				type,
				() => {
					this.#composing = type === 'compositionstart';
					if (!this.#composing) this.#checker?.update();
				},
				{ signal },
			);
		doc.addEventListener(
			'selectionchange',
			() => {
				if (this.#typedAt === undefined || this.#caret() === this.#typedAt) return;
				this.#typedAt = undefined;
				this.#checker?.update();
				this.#drawSoon();
			},
			{ signal },
		);
		editor.addEventListener('focusout', () => setTimeout(() => this.#gone(editor)), { signal });
		// Before the viewer's own listeners, which act on the shape and not on its text.
		editor.addEventListener('keydown', (event) => this.#keydown(event), { signal, capture: true });
		editor.addEventListener('contextmenu', (event) => this.#contextMenu(event), {
			signal,
			capture: true,
		});
	}

	#gone(editor: HTMLElement): void {
		if (this.#editor === editor && !editor.isConnected) this.#leave();
	}

	/** The editor closed, or the check was turned off while it is open. */
	#leave(): void {
		const editor = this.#editor;
		this.#menu?.remove();
		this.#menu = undefined;
		this.#listeners?.abort();
		this.#checker?.stop();
		cancelAnimationFrame(this.#frame);
		this.#frame = 0;
		this.#paint([]);
		this.#editor = undefined;
		this.#text = undefined;
		this.#typedAt = undefined;
		this.#composing = false;
		// The browser's own check is the reader's again.
		if (editor?.isConnected)
			editor.spellcheck = Boolean(this.options.getOptions()?.checkSpellingAsYouType);
	}

	/** The caret in the text, when nothing is selected. */
	#caret(): number | undefined {
		const selection = this.#editor?.ownerDocument.getSelection();
		if (!selection?.isCollapsed) return undefined;
		return this.#text?.offset(selection.anchorNode, selection.anchorOffset);
	}

	#drawSoon(): void {
		this.#frame ||= requestAnimationFrame(() => {
			this.#frame = 0;
			this.#draw();
		});
	}

	#draw(): void {
		const text = this.#read();
		if (text && !this.#current) {
			this.#start();
			this.#checker?.update();
		}
		const checker = this.#checker;
		if (!text || !checker) return this.#paint([]);
		this.#paint(
			text.paragraphs
				.flatMap((paragraph) => checker.marks(paragraph))
				.flatMap((mark) => {
					const range = text.range(mark.from, mark.to);
					return range ? [{ mark, range }] : [];
				}),
		);
	}

	#paint(painted: Painted[]): void {
		for (const { mark, range } of this.#painted)
			CSS.highlights.get(HIGHLIGHTS[mark.kind])?.delete(range);
		this.#painted = painted;
		for (const { mark, range } of painted) highlight(mark.kind).add(range);
	}

	/** The finding the selection is in. */
	#atSelection(): Painted | undefined {
		const selection = this.#editor?.ownerDocument.getSelection();
		if (!selection?.rangeCount) return undefined;
		const own = selection.getRangeAt(0);
		return this.#painted.find(
			({ range }) =>
				range.comparePoint(own.startContainer, own.startOffset) === 0 &&
				range.comparePoint(own.endContainer, own.endOffset) === 0,
		);
	}

	#contextMenu(event: MouseEvent): void {
		const { clientX: x, clientY: y } = event;
		const under = this.#painted.find(({ range }) =>
			[...range.getClientRects()].some(
				(box) => box.left <= x && x <= box.right && box.top <= y && y <= box.bottom,
			),
		);
		// The menu key and Shift+F10 open it for the caret, wherever the pointer is.
		const found = under ?? (event.button === 2 ? undefined : this.#atSelection());
		if (!found) return;
		event.preventDefault();
		event.stopPropagation();
		this.#openMenu(found, under ? { x, y } : undefined);
	}

	/** Alt+F7, as in Office: selects the next finding and opens what can be done about it. */
	#keydown(event: KeyboardEvent): void {
		if (event.key !== 'F7' || !event.altKey || event.ctrlKey || event.metaKey || event.shiftKey)
			return;
		event.preventDefault();
		event.stopPropagation();
		this.#typedAt = undefined;
		this.#draw();
		const selection = this.#editor?.ownerDocument.getSelection();
		const here = selection?.rangeCount ? selection.getRangeAt(0) : undefined;
		const next =
			this.#painted.find(
				({ range }) => here && range.compareBoundaryPoints(Range.END_TO_START, here) >= 0,
			) ?? this.#painted[0];
		if (!next) return this.#say(proofingText(this.#locale)('No more errors are marked.'));
		selection?.removeAllRanges();
		selection?.addRange(next.range.cloneRange());
		this.#openMenu(next);
	}

	#openMenu(found: Painted, at?: { x: number; y: number }): void {
		const editor = this.#editor;
		const checker = this.#checker;
		if (!editor || !checker) return;
		const doc = editor.ownerDocument;
		// Keeps the editor open while the menu has the focus.
		const release = this.tools.captureInlineSymbolCaret(doc);
		if (!release) return;
		const menu = findingMenu(found.mark, checker, {
			locale: this.#locale,
			canEdit: true,
			replace: (value) => this.#replace(found.mark, value),
			failed: (message) => {
				this.#say(message);
				void alertDialog({ title: menu.label, message, host: editor });
			},
		});
		definePptxContextMenu(customElements);
		const box = found.range.getBoundingClientRect();
		const element = doc.createElement('pptx-ui-context-menu') as HTMLElement & {
			state: OfficeMenuState;
		};
		element.state = {
			x: at?.x ?? box.left,
			y: at?.y ?? box.bottom,
			label: menu.label,
			items: menu.items,
		};
		const close = (): void => {
			element.remove();
			if (this.#menu === element) this.#menu = undefined;
			release();
		};
		element.addEventListener('menu-close', close);
		element.addEventListener('menu-request', (event) => {
			close();
			menu.run((event as CustomEvent<{ id: string }>).detail.id);
		});
		this.#menu = element;
		// Inside the viewer, so that it has the viewer's theme.
		this.root.append(element);
	}

	/** Types a suggestion over the finding, so that the browser keeps it as one step to undo. */
	#replace(mark: ProofingMark, value: string): void {
		const doc = this.#editor?.ownerDocument;
		const text = this.#read();
		const selection = doc?.getSelection();
		if (!doc || !text || !selection || text.text.slice(mark.from, mark.to) !== mark.text) return;
		const range = text.range(mark.from, mark.to);
		if (!range) return;
		selection.removeAllRanges();
		selection.addRange(range);
		doc.execCommand('insertText', false, value);
		this.#typedAt = undefined;
	}

	/** Tells a screen reader. */
	#say(message: string): void {
		const doc = this.root.ownerDocument;
		if (!this.#status?.isConnected) {
			this.#status = doc.createElement('div');
			this.#status.setAttribute('role', 'status');
			this.#status.style.cssText =
				'position:fixed;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap';
			doc.body.append(this.#status);
		}
		const status = this.#status;
		status.textContent = '';
		// A region that is new, or says the same again, is only read when its text comes later.
		setTimeout(() => (status.textContent = message), 100);
	}
}

/** Checks every text box of the viewer until `signal` ends it. */
export function startInlineProofing(
	root: HTMLElement,
	options: InlineProofingOptions,
	signal: AbortSignal,
	tools: InlineEditorTools,
): void {
	if (signal.aborted) return;
	const session = new InlineProofingSession(root, options, tools);
	const owner = { root, checker: () => session.checker() };
	const open = (editor: HTMLElement | null | undefined): void => {
		if (!signal.aborted && editor && options.getEditingElement() && session.checker())
			session.open(editor);
	};
	root.addEventListener(
		'focusin',
		({ target }) =>
			// A viewer can give the editor the focus before it says which element is edited.
			void setTimeout(() => open((target as Element | null)?.closest?.<HTMLElement>(EDITOR))),
		{ signal },
	);
	inlineCheckers.add(owner);
	signal.addEventListener('abort', () => {
		inlineCheckers.delete(owner);
		session.close();
	});
	// The one that was open while this part was loading.
	open([...root.querySelectorAll<HTMLElement>(EDITOR)].find((editor) => editor.matches(':focus')));
}
