/**
 * typed-ahead.ts: what this page is typing in front of a word (words-ahead.ts), until it is clear
 * whether that is another word or part of this one.
 */
import type { TextPage } from './text-page';
import { isLetter, isWithin, type Unit, unitsOf, wordsAt, type YText } from './text-units';
import type { Edge } from './word-changes';

/** Letters typed in front of a word are part of it when nothing more comes. */
const DELAY = 1500;

interface Open extends Edge {
	readonly textId: string;
	readonly text: YText;
	readonly timer?: ReturnType<typeof setTimeout>;
}

export class TypedAhead {
	readonly #page: TextPage;
	/** Nothing more came. */
	readonly #onDone: () => void;
	#open: Open | undefined;

	constructor(page: TextPage, onDone: () => void) {
		this.#page = page;
		this.#onDone = onDone;
	}

	get text(): { readonly textId: string; readonly text: YText } | undefined {
		return this.#open;
	}

	/** The first of them. Inside a transaction. */
	start(textId: string, text: YText, edge: Edge): void {
		this.finish();
		this.#open = { ...edge, textId, text };
		this.#page.notes.add(textId, { kind: 'typing', ...edge.range, targets: edge.targets });
	}

	/** Whether what was typed goes on with them. */
	follow(textId: string, units: readonly Unit[]): boolean {
		const open = this.#open;
		if (open?.textId !== textId) {
			return false;
		}
		const { range } = open;
		const isTyped = (unit: Unit | undefined): boolean =>
			unit !== undefined && isWithin(range, unit);
		const alive = units.filter((unit) => unit.alive);
		const next = alive.find(
			(unit, index) =>
				unit.isNew && [unit, alive[index - 1], alive[index + 1]].some((other) => isTyped(other)),
		);
		if (!next) {
			return false;
		}
		clearTimeout(open.timer);
		if (!isLetter(next)) {
			// That was a word of its own.
			this.#open = undefined;
			return true;
		}
		const timer = setTimeout(this.#onDone, DELAY);
		(timer as { unref?: () => void }).unref?.();
		const length = Math.max(next.clock + 1 - range.clock, range.length);
		this.#open = { ...open, range: { ...range, length }, timer };
		return true;
	}

	/** It was not another word. Inside a transaction. */
	finish(): void {
		const open = this.#open;
		if (!open) {
			return;
		}
		clearTimeout(open.timer);
		this.#open = undefined;
		const { range, targets, text, textId } = open;
		const alive = (unitsOf(text) ?? []).filter((unit) => unit.alive);
		const last = alive.findIndex(
			(unit, index) =>
				isWithin(range, unit) && !(alive[index + 1] && isWithin(range, alive[index + 1]!)),
		);
		if (
			last >= 0 &&
			alive[last + 1] &&
			wordsAt(alive, [last, last + 1]).some(({ at }) => at.length > 1)
		) {
			this.#page.notes.add(textId, { kind: 'edge', ...range, targets });
		}
	}
}
