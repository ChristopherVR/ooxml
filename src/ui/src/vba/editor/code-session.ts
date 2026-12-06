/**
 * The code pane's editing: its text buffer and undo history, and how an edit reaches both and the
 * textarea. Every edit (typing, a pane command, undo, redo) writes only the changed range into the
 * textarea and updates only the changed lines of the buffer.
 *
 * @module vba/editor/code-session
 */
import { CodeBuffer, inputEdit } from './code-buffer';
import { CodeHistory, type CodeEdit } from './code-history';

/** The code pane's change event: `{ source }` after each edit. */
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

/** What the session needs from the pane. */
export interface CodeSessionHost {
	readonly area: HTMLTextAreaElement | null;
	readonly readOnly: boolean;
	/** Called after every edit. */
	changed(): void;
}

export class CodeSession {
	readonly buffer = new CodeBuffer();
	readonly history = new CodeHistory();

	constructor(private readonly host: CodeSessionHost) {}

	/** Replace `start`..`end` with `insert` as one undo step and select `select` after it. */
	replace(start: number, end: number, insert: string, select?: readonly [number, number]): void {
		const area = this.host.area;
		if (!area || this.host.readOnly) return;
		const removed = this.buffer.text.slice(start, end);
		if (!removed && !insert) return;
		const edit: CodeEdit = {
			at: start,
			removed,
			inserted: insert,
			before: [area.selectionStart, area.selectionEnd],
			after: select ?? [start + insert.length, start + insert.length],
		};
		this.write(edit);
		this.history.push(edit, false);
		this.host.changed();
	}

	undo(): void {
		this.travel(this.history.undo(), true);
	}
	redo(): void {
		this.travel(this.history.redo(), false);
	}

	private travel(edit: CodeEdit | null, back: boolean): void {
		if (!edit || !this.host.area || this.host.readOnly) return;
		this.write({
			at: edit.at,
			removed: back ? edit.inserted : edit.removed,
			inserted: back ? edit.removed : edit.inserted,
			before: edit.after,
			after: back ? edit.before : edit.after,
		});
		this.host.changed();
	}

	/** Apply an edit to the textarea (only the changed range) and to the buffer. */
	private write(edit: CodeEdit): void {
		const area = this.host.area;
		if (!area) return;
		const top = area.scrollTop;
		area.setRangeText(edit.inserted, edit.at, edit.at + edit.removed.length);
		area.scrollTop = top;
		area.setSelectionRange(edit.after[0], edit.after[1]);
		this.buffer.apply(edit);
	}

	/**
	 * The textarea's own input (typing, paste, cut, drop) from the selection `before`: one undo
	 * step, found near the caret. False when nothing changed.
	 */
	input(event: InputEvent, before: readonly [number, number]): boolean {
		const area = this.host.area;
		if (!area) return false;
		const next = area.value;
		const after: [number, number] = [area.selectionStart, area.selectionEnd];
		const edit = inputEdit(this.buffer.text, next, before, after);
		if (!edit) return false;
		this.buffer.apply(edit, next);
		this.history.push(edit, event.inputType === 'insertText' && edit.inserted.length === 1);
		this.host.changed();
		return true;
	}
}
