import type { VisioText } from 'ooxml-core/visio';
import type { VisioFormattedSpan } from 'ooxml-core/visio/ui';
import { TextHistory, type TextChange, type TextMoment } from './formatted-text-history';
import {
	characterBeside,
	rangeIn,
	readText,
	selectedIn,
	selectIn,
	selectionAt,
	type TextRange,
} from './formatted-text-offsets';
import { forgetPaint, paintText } from './formatted-text-paint';

export interface FormattedTextHost {
	/** The plain text field that holds the text and the selection. */
	source: HTMLTextAreaElement;
	/** The characters that wait for a format of their own, with the text at `value`. */
	spans(): readonly VisioFormattedSpan[];
	/** The text and its waiting formats of an earlier moment came back. */
	restored(spans: readonly VisioFormattedSpan[]): void;
	/** Keys that the editor itself acts on. */
	key(event: KeyboardEvent): void;
	/** The selection moved. */
	selected(): void;
}

/**
 * The text of a shape while it is edited, each character in its own format. It stands in front of the
 * plain text field and hands every change to it, so the field stays the one place that has the text and
 * the selection: what Insert Symbol, Spelling and the other commands do to the field shows here too.
 *
 * The browser moves the insertion point, selects and composes text (input methods). Every other change
 * is made to the text and painted anew, which keeps typed text plain and the formats in place.
 */
export class FormattedTextBox {
	readonly box: HTMLElement;
	readonly #host: FormattedTextHost;
	readonly #events: AbortController;
	readonly #history = new TextHistory();
	#now: TextMoment;
	#change: TextChange = 'other';
	#composing = false;
	/** Set while the selection of the field is copied here or the other way round. */
	#syncing = false;
	/** The selection both had when it was last copied; the events that tell of it come later. */
	#synced: readonly [start: number, end: number] = [0, 0];
	#paint: (() => void) | undefined;
	/** The text the box shows; offsets of another text would be places in the wrong one. */
	#shown: string | undefined;

	constructor(host: FormattedTextHost) {
		this.#host = host;
		const { source } = host;
		const doc = source.ownerDocument;
		const box = (this.box = doc.createElement('div'));
		box.id = 'edit-text-formatted';
		box.className = 'inline-text formatted';
		box.contentEditable = 'plaintext-only';
		// Browsers without it: the changes are ours in either case.
		if (box.contentEditable !== 'plaintext-only') box.contentEditable = 'true';
		box.tabIndex = 0;
		box.setAttribute('role', 'textbox');
		box.setAttribute('aria-multiline', 'true');
		box.setAttribute('aria-label', source.getAttribute('aria-label') ?? '');
		box.spellcheck = source.spellcheck;
		this.#now = this.#moment();
		const Abort = doc.defaultView?.AbortController ?? AbortController;
		this.#events = new Abort();
		this.#wire({ signal: this.#events.signal });
		source.classList.add('behind-formatted');
		source.setAttribute('aria-hidden', 'true');
		source.tabIndex = -1;
	}
	get composing(): boolean {
		return this.#composing;
	}
	/** Take the place of the field, with its selection, and the keyboard when it had that. */
	open(parent: HTMLElement, focus: boolean): void {
		parent.append(this.box);
		if (focus) this.focus();
	}
	close(): void {
		this.#events.abort();
		this.box.remove();
		const { source } = this.#host;
		source.classList.remove('behind-formatted');
		source.removeAttribute('aria-hidden');
		source.removeAttribute('tabindex');
	}
	focus(): void {
		this.box.focus({ preventScroll: true });
		this.#select();
	}
	/** Show the text of the field in the formats of `text`, `scale` pixels to an inch. */
	show(text: VisioText, scale: number): void {
		const paint = () => {
			// The insertion point may have moved here without the event for it having come yet.
			if (!this.#fieldMoved) this.#read();
			this.#syncing = true;
			const painted = paintText(this.box, text, scale);
			this.#shown = text.plainText;
			this.#syncing = false;
			this.#select(painted);
		};
		// An input method works on the characters that are there now.
		if (this.#composing) this.#paint = paint;
		else paint();
	}
	#moment(): TextMoment {
		const { value, selectionStart: start, selectionEnd: end } = this.#host.source;
		return { value, start, end, spans: this.#host.spans() };
	}
	/** The field changed, by us or by a command: remember what it was. */
	#follow(): void {
		// Everything an input method composes in one go is one step.
		if (this.#composing) return;
		const now = this.#moment();
		if (now.value !== this.#now.value) this.#history.add(this.#now, now, this.#change);
		this.#now = now;
		this.#change = 'other';
	}
	#wire(options: AddEventListenerOptions): void {
		const { box } = this;
		const { source } = this.#host;
		const doc = box.ownerDocument;
		source.addEventListener('input', () => this.#follow(), options);
		// A dialog that closes gives the keyboard back; a click puts the insertion point afterwards.
		box.addEventListener('focus', () => this.#select(), options);
		// Commands put the keyboard and the selection in the field.
		source.addEventListener('focus', () => this.focus(), options);
		source.addEventListener(
			'select',
			() => {
				if (this.#fieldMoved) this.#select();
			},
			options,
		);
		doc.addEventListener('selectionchange', () => this.#read(), options);
		box.addEventListener('beforeinput', (event) => this.#before(event), options);
		box.addEventListener(
			'input',
			(event) => {
				event.stopPropagation();
				this.#composed();
			},
			options,
		);
		box.addEventListener(
			'compositionstart',
			() => {
				// What is typed replaces the selection; across formats the browser would mix them.
				const { start, end } = this.#selection();
				if (start !== end) this.#replace(start, end, '', 'other');
				this.#composing = true;
			},
			options,
		);
		box.addEventListener(
			'compositionend',
			() => {
				this.#composing = false;
				forgetPaint(box);
				this.#composed();
				this.#follow();
				const paint = this.#paint;
				this.#paint = undefined;
				paint?.();
			},
			options,
		);
		box.addEventListener(
			'keydown',
			(event) => {
				if (event.isComposing) return event.stopPropagation();
				// A command goes by the selection of the field, and the event for it comes later.
				this.#read();
				const letter = event.key.toLowerCase();
				if (
					(event.ctrlKey || event.metaKey) &&
					!event.altKey &&
					(letter === 'z' || letter === 'y')
				) {
					event.preventDefault();
					event.stopPropagation();
					this.#step(letter === 'y' || event.shiftKey);
				} else this.#host.key(event);
			},
			options,
		);
		for (const name of ['copy', 'cut'] as const)
			box.addEventListener(name, (event) => this.#copy(event), options);
		box.addEventListener(
			'paste',
			(event) => {
				event.preventDefault();
				event.stopPropagation();
				const { start, end } = this.#selection();
				this.#replace(start, end, event.clipboardData?.getData('text/plain') ?? '', 'other');
			},
			options,
		);
		for (const name of ['pointerdown', 'click', 'dblclick', 'contextmenu'])
			box.addEventListener(name, (event) => event.stopPropagation(), options);
		for (const name of ['mouseup', 'keyup'])
			box.addEventListener(name, () => this.#host.selected(), options);
	}
	#selection(): TextRange {
		const { selectionStart: start, selectionEnd: end } = this.#host.source;
		return selectedIn(this.box) ?? { start, end };
	}
	/** Whether the selections here and in the field are to be the same now. */
	get #follows(): boolean {
		return (
			!this.#syncing &&
			!this.#composing &&
			(this.box.getRootNode() as Document | ShadowRoot).activeElement === this.box &&
			this.#host.source.value === this.#shown
		);
	}
	/** Whether a command, or a change of the text, moved the selection of the field. */
	get #fieldMoved(): boolean {
		const { selectionStart, selectionEnd } = this.#host.source;
		return selectionStart !== this.#synced[0] || selectionEnd !== this.#synced[1];
	}
	/** The selection here, in the field. */
	#read(): void {
		// Without the keyboard, painting moves the selection here and nobody else does.
		const { source } = this.#host;
		if (!this.#follows) return;
		const range = selectedIn(this.box);
		if (!range) return;
		if (range.start === source.selectionStart && range.end === source.selectionEnd) return;
		this.#syncing = true;
		source.setSelectionRange(range.start, range.end, range.backward ? 'backward' : 'forward');
		this.#syncing = false;
		this.#synced = [range.start, range.end];
		const { value } = source;
		if (value === this.#now.value) this.#now = { ...this.#now, start: range.start, end: range.end };
		this.#host.selected();
	}
	/** The selection of the field, here, while the keyboard is here. */
	#select(painted = false): void {
		const { box } = this;
		if (!this.#follows) return;
		const { selectionStart: start, selectionEnd: end, selectionDirection } = this.#host.source;
		this.#synced = [start, end];
		// Asking for the selection lays the text out, which the painted text will be once more anyway.
		const range = painted ? undefined : selectedIn(box);
		if (range?.start === start && range.end === end) return;
		this.#syncing = true;
		selectIn(box, { start, end, backward: selectionDirection === 'backward' });
		this.#syncing = false;
	}
	#replace(start: number, end: number, text: string, change: TextChange): void {
		const { source } = this.#host;
		const plain = text.replace(/\r\n?/g, '\n');
		if (start === end && !plain) return;
		this.#change = change;
		this.#syncing = true;
		source.setRangeText(plain, start, end, 'end');
		this.#syncing = false;
		source.dispatchEvent(new Event('input', { bubbles: true }));
	}
	#before(event: InputEvent): void {
		event.stopPropagation();
		const { inputType: type } = event;
		if (this.#composing || event.isComposing || /Composition/.test(type)) return;
		event.preventDefault();
		if (type.startsWith('history')) return this.#step(type === 'historyRedo');
		if (type.startsWith('format')) return;
		const target = event.getTargetRanges?.()[0];
		const { start, end } = (target && rangeIn(this.box, target)) ?? this.#selection();
		if (type.startsWith('delete')) return this.#erase(start, end, type);
		const text =
			type === 'insertParagraph' || type === 'insertLineBreak'
				? '\n'
				: (event.data ?? event.dataTransfer?.getData('text/plain') ?? '');
		this.#replace(start, end, text, type === 'insertText' ? 'type' : 'other');
	}
	#erase(start: number, end: number, type: string): void {
		if (start !== end) return this.#replace(start, end, '', end - start === 1 ? 'erase' : 'other');
		// Chromium tells no range in a shadow tree.
		const forward = type.endsWith('Forward');
		const far = this.#reach(type, forward);
		if (far) return this.#replace(far.start, far.end, '', 'other');
		const near = characterBeside(this.#host.source.value, start, forward);
		if (forward) this.#replace(start, end + near, '', 'erase');
		else this.#replace(start - near, end, '', 'erase');
	}
	/** What deleting a word or up to an end of the line takes; `undefined` for a character. */
	#reach(type: string, forward: boolean): TextRange | undefined {
		const unit = /Word/.test(type)
			? 'word'
			: /SoftLine/.test(type)
				? 'lineboundary'
				: /HardLine/.test(type)
					? 'paragraphboundary'
					: undefined;
		const selection = unit && selectionAt(this.box);
		// The selection follows the text once it has changed.
		selection?.modify?.('extend', forward ? 'forward' : 'backward', unit!);
		const range = selection ? selectedIn(this.box) : undefined;
		return range && range.start !== range.end ? range : undefined;
	}
	/** The browser changed the text itself, as an input method does. */
	#composed(): void {
		const { source } = this.#host;
		const text = readText(this.box);
		this.#shown = text;
		if (text === source.value) return;
		const at = selectedIn(this.box);
		this.#syncing = true;
		source.value = text;
		const { length } = text;
		source.setSelectionRange(at?.start ?? length, at?.end ?? length);
		this.#syncing = false;
		if (!this.#composing) forgetPaint(this.box);
		source.dispatchEvent(new Event('input', { bubbles: true }));
	}
	#copy(event: ClipboardEvent): void {
		event.stopPropagation();
		const { start, end } = this.#selection();
		event.preventDefault();
		if (start === end) return;
		event.clipboardData?.setData('text/plain', this.#host.source.value.slice(start, end));
		if (event.type === 'cut') this.#replace(start, end, '', 'other');
	}
	#step(redo: boolean): void {
		const { source } = this.#host;
		const now = this.#moment();
		const moment = redo ? this.#history.redo(now) : this.#history.undo(now);
		if (!moment) return;
		this.#syncing = true;
		source.value = moment.value;
		source.setSelectionRange(moment.start, moment.end);
		this.#syncing = false;
		this.#now = moment;
		this.#host.restored(moment.spans);
	}
}
