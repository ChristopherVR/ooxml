import { html, nothing, type PropertyValues } from 'lit';
import { OfficeElement, controlStyles, flag } from '../../base';
import { definer } from '../../registry';
import {
	vbaTranslator,
	vbaUiStrings,
	type VbaTranslate,
	type VbaUiStrings,
} from '../strings/index';
import type { VbaDiagnosticEntry, VbaHighlighter, VbaProcedureEntry } from '../types';
import { closedFind, refind, renderFind, step, type CodeFindState } from './code-find';
import { CodeHistory, applyEdit, diffText, type CodeEdit } from './code-history';
import { CodeKeys } from './code-keys';
import { renderLines, visibleWindow, LINE_HEIGHT, type CodeWindow } from './code-lines';
import css from './code-pane.css?raw';
import { WindowHighlighter } from './code-segments';
import { lineStarts, offsetOf, positionOf, procedureAt, splitLines } from './code-text';

export const VBA_CODE_CHANGE_EVENT = 'office-vba-code-change';

/** Timings of the last edit, for performance checks: what a keystroke cost. */
export interface VbaCodePaneMetrics {
	/** Milliseconds from the input event to the redrawn lines. */
	inputMs: number;
	/** Milliseconds the host highlighter took for the last window (0 when cached). */
	highlightMs: number;
	/** Lines the last highlighter call covered. */
	highlightLines: number;
}

/**
 * `<office-ui-vba-code-pane>`: one module's code window. A `<textarea>` holds the text (so typing,
 * selection, IME, clipboard and screen readers are the browser's own) under an overlay that draws
 * only the visible lines: line numbers, the host highlighter's tokens, squiggles under
 * `diagnostics` and find matches. A 5,000-line module costs a keystroke what a 60-line one does.
 * `value` is the source (its line endings are kept); a host write replaces it and clears undo.
 * Tab and Shift+Tab indent; Escape then Tab leaves the code. Ctrl+Z and Ctrl+Y undo and redo,
 * Ctrl+F finds and Ctrl+H replaces within the module, F3 finds again. Emits
 * `office-vba-code-change` `{ source }` after each edit.
 */
export class OfficeUiVbaCodePane extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		readOnly: { attribute: 'read-only', ...flag },
		label: { type: String },
		highlighter: { attribute: false },
		diagnostics: { attribute: false },
		procedures: { attribute: false },
		locale: { type: String },
		strings: { attribute: false },
		find: { state: true },
	};
	declare readOnly: boolean;
	declare label: string;
	declare highlighter: VbaHighlighter | null;
	declare diagnostics: readonly VbaDiagnosticEntry[];
	declare procedures: readonly VbaProcedureEntry[];
	declare locale: string;
	declare strings: Partial<VbaUiStrings> | null;
	declare find: CodeFindState;

	private text = '';
	private crlf = false;
	private lines: string[] = [''];
	private starts: number[] = [0];
	private readonly history = new CodeHistory();
	private readonly tokens = new WindowHighlighter();
	private readonly keys = new CodeKeys(this);
	private window: CodeWindow = { from: 0, to: 0 };
	private selection: readonly [number, number] = [0, 0];
	private readonly last: VbaCodePaneMetrics = { inputMs: 0, highlightMs: 0, highlightLines: 0 };

	constructor() {
		super();
		this.readOnly = false;
		this.label = '';
		this.highlighter = null;
		this.diagnostics = [];
		this.procedures = [];
		this.locale = '';
		this.strings = null;
		this.find = closedFind;
	}

	/** The module's source, with the line endings it was given. */
	get value(): string {
		return this.crlf ? this.text.replace(/\n/g, '\r\n') : this.text;
	}
	set value(source: string) {
		const text = String(source ?? '').replace(/\r\n?/g, '\n');
		this.crlf = /\r\n/.test(String(source ?? ''));
		if (text === this.text) return;
		this.load(text);
		this.history.clear();
		const area = this.area;
		if (area) area.value = text;
		this.requestUpdate();
	}

	get metrics(): VbaCodePaneMetrics {
		return { ...this.last };
	}
	get canUndo(): boolean {
		return this.history.canUndo;
	}
	get canRedo(): boolean {
		return this.history.canRedo;
	}
	/** 1-based caret line and column. */
	get caret(): { line: number; column: number } {
		return positionOf(this.starts, this.area?.selectionStart ?? this.selection[0]);
	}
	/** The procedure the caret is in, or null in the declarations. */
	get currentProcedure(): VbaProcedureEntry | null {
		return procedureAt(this.procedures, this.caret.line);
	}

	get t(): VbaTranslate {
		return vbaTranslator(vbaUiStrings(this.locale, this.strings));
	}
	get area(): HTMLTextAreaElement | null {
		return this.renderRoot.querySelector('textarea');
	}
	/** The text as the textarea holds it (`
` line ends). */
	get code(): string {
		return this.text;
	}
	/** Where each line of `code` starts. */
	get offsets(): readonly number[] {
		return this.starts;
	}

	private load(text: string): void {
		this.text = text;
		this.lines = splitLines(text);
		this.starts = lineStarts(text);
	}

	focusCode(): void {
		this.area?.focus();
	}

	/** Put the caret at a 1-based line and column, scroll it into view and focus the code. */
	reveal(line: number, column = 1, length = 0): void {
		const area = this.area;
		if (!area) return;
		const at = offsetOf(this.starts, this.text, line, column);
		const end = Math.min(at + Math.max(0, length), this.text.length);
		area.focus();
		area.setSelectionRange(at, end);
		this.selection = [at, end];
		this.scrollToLine(Math.max(0, Math.trunc(line) - 1));
		this.history.seal();
		this.requestUpdate();
	}

	private scrollToLine(index: number): void {
		const area = this.area;
		if (!area) return;
		const top = index * LINE_HEIGHT;
		const height = area.clientHeight || LINE_HEIGHT * 20;
		if (top < area.scrollTop || top + LINE_HEIGHT > area.scrollTop + height)
			area.scrollTop = Math.max(0, top - Math.floor(height / 3));
		this.onScroll();
	}

	/** Replace `start`..`end` with `insert` as one undo step and select `select` after it. */
	replace(start: number, end: number, insert: string, select?: readonly [number, number]): void {
		const area = this.area;
		if (!area || this.readOnly) return;
		const before: [number, number] = [area.selectionStart, area.selectionEnd];
		const next = this.text.slice(0, start) + insert + this.text.slice(end);
		const after = select ?? [start + insert.length, start + insert.length];
		this.commit(next, diffText(this.text, next, before, after), false);
	}

	undo(): void {
		this.travel(this.history.undo(), true);
	}
	redo(): void {
		this.travel(this.history.redo(), false);
	}

	private travel(edit: CodeEdit | null, back: boolean): void {
		const area = this.area;
		if (!edit || !area || this.readOnly) return;
		const next = applyEdit(this.text, edit, back);
		area.value = next;
		const [from, to] = back ? edit.before : edit.after;
		area.setSelectionRange(from, to);
		this.changed(next);
	}

	/** Write `next` into the textarea (keeping undo ours, not the browser's) and record `edit`. */
	private commit(next: string, edit: CodeEdit | null, typing: boolean): void {
		const area = this.area;
		if (!area) return;
		if (area.value !== next) {
			const top = area.scrollTop;
			area.value = next;
			area.scrollTop = top;
		}
		if (edit) {
			area.setSelectionRange(edit.after[0], edit.after[1]);
			this.history.push(edit, typing);
		}
		this.changed(next);
	}

	private changed(next: string): void {
		const began = performance.now();
		this.load(next);
		this.selection = [this.area?.selectionStart ?? 0, this.area?.selectionEnd ?? 0];
		// Either write renders at once (updates are synchronous); one is enough.
		if (this.find.open) this.find = refind(this.find, this.text, this.selection[0]);
		else this.requestUpdate();
		this.last.inputMs = performance.now() - began;
		this.fire(VBA_CODE_CHANGE_EVENT, { source: this.value });
	}

	/** The textarea's own input (typing, paste, cut, drop): diff it into one undo step. */
	onInput(event: InputEvent): void {
		const area = this.area;
		if (!area) return;
		const after: [number, number] = [area.selectionStart, area.selectionEnd];
		const edit = diffText(this.text, area.value, this.selection, after);
		const typing = event.inputType === 'insertText' && !!edit && edit.inserted.length === 1;
		if (edit) this.history.push(edit, typing);
		this.changed(area.value);
	}

	/** Remember the selection an input starts from. */
	noteSelection(): void {
		const area = this.area;
		if (area) this.selection = [area.selectionStart, area.selectionEnd];
	}

	onScroll(): void {
		const area = this.area;
		if (!area) return;
		const layer = this.renderRoot.querySelector<HTMLElement>('.layer');
		const gutter = this.renderRoot.querySelector<HTMLElement>('.gutter-layer');
		if (layer) layer.style.transform = `translate(${-area.scrollLeft}px, ${-area.scrollTop}px)`;
		if (gutter) gutter.style.transform = `translateY(${-area.scrollTop}px)`;
		const wanted = visibleWindow(area.scrollTop, area.clientHeight, this.lines.length);
		if (wanted.from < this.window.from || wanted.to > this.window.to) this.requestUpdate();
	}

	openFind(replace: boolean): void {
		const area = this.area;
		const picked = area ? this.text.slice(area.selectionStart, area.selectionEnd) : '';
		const query = picked && !picked.includes('\n') ? picked : this.find.query;
		this.find = refind(
			{ ...this.find, open: true, replace, query, note: '' },
			this.text,
			this.selection[0],
		);
		this.renderRoot.querySelector<HTMLInputElement>('.find-query')?.select();
		this.renderRoot.querySelector<HTMLInputElement>('.find-query')?.focus();
	}

	findStep(back: boolean): void {
		const area = this.area;
		const caret = back ? (area?.selectionStart ?? 0) : (area?.selectionEnd ?? 0);
		if (!this.find.open || !this.find.query) return this.openFind(false);
		this.find = step(this.find, caret, back);
		this.selectMatch();
	}

	private selectMatch(): void {
		const at = this.find.matches[this.find.current];
		const area = this.area;
		if (at === undefined || !area) return;
		const end = at + this.find.query.length;
		area.setSelectionRange(at, end);
		this.selection = [at, end];
		this.scrollToLine(positionOf(this.starts, at).line - 1);
	}

	private replaceOne(): void {
		const at = this.find.matches[this.find.current];
		if (at === undefined) return;
		const insert = this.find.replacement;
		this.replace(at, at + this.find.query.length, insert);
		this.find = step(this.find, at + insert.length, false);
		this.selectMatch();
	}

	private replaceAll(): void {
		const { matches, query, replacement } = this.find;
		if (!matches.length) return;
		let next = '';
		let from = 0;
		for (const at of matches) {
			next += this.text.slice(from, at) + replacement;
			from = at + query.length;
		}
		next += this.text.slice(from);
		const count = matches.length;
		this.replace(0, this.text.length, next, [0, 0]);
		this.find = { ...this.find, note: this.t('replacedCount', { count }) };
	}

	protected override firstUpdated(): void {
		const area = this.area;
		if (area) area.value = this.text;
	}

	protected override willUpdate(changed: PropertyValues<this>): void {
		if (changed.has('highlighter')) this.tokens.reset();
	}

	protected override render() {
		const t = this.t;
		const area = this.area;
		this.window = visibleWindow(area?.scrollTop ?? 0, area?.clientHeight ?? 0, this.lines.length);
		const drawn = renderLines({
			lines: this.lines,
			starts: this.starts,
			window: this.window,
			tokens: this.tokens,
			highlighter: this.highlighter,
			diagnostics: this.diagnostics,
			find: this.find,
		});
		this.last.highlightMs = this.tokens.lastMs;
		this.last.highlightLines = this.tokens.lastLines;
		const caret = positionOf(this.starts, area?.selectionStart ?? this.selection[0]);
		const procedure = procedureAt(this.procedures, caret.line);
		const scroll = `translate(${-(area?.scrollLeft ?? 0)}px, ${-(area?.scrollTop ?? 0)}px)`;
		return html`<div class="bar"
				><select
					class="procedure"
					aria-label=${t('procedure')}
					@change=${(event: Event) => this.reveal(Number((event.target as HTMLSelectElement).value) || 1)}
					><option value="0" ?selected=${!procedure}>${t('declarations')}</option
					>${this.procedures.map(
						(entry) =>
							html`<option value=${entry.line} ?selected=${entry === procedure}
								>${entry.kind ? `${entry.name} (${entry.kind})` : entry.name}</option
							>`,
					)}</select
				><span class="position">${t('position', caret)}</span>${
					this.readOnly ? html`<span class="read-only">${t('readOnly')}</span>` : nothing
				}</div
			>${renderFind(this.find, t, this.readOnly, {
				change: (next) => {
					this.find = refind({ ...this.find, ...next }, this.text, this.selection[0]);
					// Searching as you type: the first match from the caret is selected.
					if (next.query !== undefined) this.selectMatch();
				},
				step: (back) => this.findStep(back),
				replaceOne: () => this.replaceOne(),
				replaceAll: () => this.replaceAll(),
				close: () => {
					this.find = { ...this.find, open: false, matches: [], current: -1 };
					this.focusCode();
				},
			})}<div class="view"
				><div class="gutter" aria-hidden="true"
					><div class="gutter-layer" style="transform: translateY(${-(area?.scrollTop ?? 0)}px)"
						>${drawn.numbers}</div
					></div
				><div class="code"
					><div class="overlay" aria-hidden="true"
						><div class="layer" style="transform: ${scroll}">${drawn.lines}</div></div
					><textarea
						wrap="off"
						spellcheck="false"
						autocapitalize="off"
						autocomplete="off"
						aria-label=${this.label ? t('codePane', { module: this.label }) : t('editorTitle')}
						aria-describedby="hint"
						?readonly=${this.readOnly}
						@input=${(event: InputEvent) => this.onInput(event)}
						@beforeinput=${(event: InputEvent) => this.keys.beforeInput(event)}
						@keydown=${(event: KeyboardEvent) => this.keys.keydown(event)}
						@scroll=${() => this.onScroll()}
						@keyup=${() => this.requestUpdate()}
						@pointerup=${() => {
							this.history.seal();
							this.requestUpdate();
						}}
						@blur=${() => this.history.seal()}
					></textarea></div></div
			><p id="hint" class="sr-only">${t('codeHint')}</p>`;
	}
}

export const defineVbaCodePane = definer('office-ui-vba-code-pane', () => OfficeUiVbaCodePane);
