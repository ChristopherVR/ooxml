import type { VisioFormattedSpan } from 'ooxml-core/visio/ui';

/** The text of the editor at one moment. */
export interface TextMoment {
	value: string;
	start: number;
	end: number;
	/** The characters that wait for a format of their own. */
	spans: readonly VisioFormattedSpan[];
}
export type TextChange = 'type' | 'erase' | 'other';

const MAX_STEPS = 200;
/** All steps together: long texts keep fewer of them. */
const MAX_CHARACTERS = 4_000_000;

/**
 * Undo and redo of what was typed. The browser forgets its own steps when the text is painted anew.
 * Characters typed after each other are one step until a space follows a word or the insertion point
 * moves, about as text fields do it.
 */
export class TextHistory {
	#undo: TextMoment[] = [];
	#redo: TextMoment[] = [];
	#last: { change: TextChange; at: number; space: boolean } | undefined;

	/** `before` was changed to `after`. */
	add(before: TextMoment, after: TextMoment, change: TextChange): void {
		const last = this.#last;
		const added = after.value.slice(before.start, after.start);
		const space = /\s$/.test(added);
		const goesOn =
			change !== 'other' &&
			last?.change === change &&
			last.at === (change === 'type' ? before.start : before.end) &&
			before.start === before.end &&
			!(last.space && !space);
		if (!goesOn) {
			this.#undo.push(before);
			this.#trim();
		}
		this.#redo = [];
		this.#last = { change, at: after.start, space };
	}
	undo(now: TextMoment): TextMoment | undefined {
		return this.#step(this.#undo, this.#redo, now);
	}
	redo(now: TextMoment): TextMoment | undefined {
		return this.#step(this.#redo, this.#undo, now);
	}
	#step(from: TextMoment[], to: TextMoment[], now: TextMoment): TextMoment | undefined {
		const moment = from.pop();
		if (moment) to.push(now);
		this.#last = undefined;
		return moment;
	}
	#trim(): void {
		let characters = 0;
		let kept = 0;
		for (let index = this.#undo.length - 1; index >= 0; index--) {
			characters += this.#undo[index]!.value.length + 1;
			if (kept && (kept >= MAX_STEPS || characters > MAX_CHARACTERS)) break;
			kept++;
		}
		this.#undo.splice(0, this.#undo.length - kept);
	}
}
