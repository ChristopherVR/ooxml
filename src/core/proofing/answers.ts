// What a host's proofing services answered, which may be anything, and what is kept of it.
import type { ProofingFinding } from '../embedding/proofing';
import { NOT_CHECKED } from './paragraph';

/** Suggestions kept of one finding, and findings of one passage. */
const SUGGESTIONS = 8;
const FINDINGS = 100;
const MESSAGE = 300;
const SUGGESTION = 1_000;

/** One line of text that can stand in the place of a finding. */
const fits = (text: unknown): text is string =>
	typeof text === 'string' &&
	text.length <= SUGGESTION &&
	text.trim() !== '' &&
	!/[\p{Cc}\uFFFC]/u.test(text);

const suggestionsOf = (answer: unknown): string[] =>
	Array.isArray(answer) ? answer.filter(fits).slice(0, SUGGESTIONS) : [];

const textOf = (answer: unknown): string | undefined =>
	typeof answer === 'string' && answer ? answer.slice(0, MESSAGE) : undefined;

/** The suggestions for each of `words` the service does not know; the others are correct. */
export function readWords(words: readonly string[], answer: unknown): (readonly string[] | null)[] {
	const found = new Map(Object.entries((answer ?? {}) as Record<string, unknown>));
	return words.map((word) => (found.has(word) ? suggestionsOf(found.get(word)) : null));
}

/** Whether `index` is inside a character: a surrogate pair, a letter with its marks, a joined emoji. */
const cuts = (text: string, index: number): boolean =>
	index > 0 &&
	(/^[\p{M}\p{Emoji_Modifier}\u200D]/u.test(text.slice(index, index + 2)) ||
		/^(\u200D|[\uD800-\uDBFF][\uDC00-\uDFFF])/.test(text.slice(index - 1, index + 1)));

/** The findings of a passage that name a part of its text, in order. */
export function readFindings(text: string, answer: unknown): ProofingFinding[] {
	if (!Array.isArray(answer)) return [];
	return (answer as (Partial<ProofingFinding> | null)[])
		.slice(0, FINDINGS)
		.flatMap((finding) => {
			const { start, end, kind } = finding ?? {};
			if (!Number.isInteger(start) || !Number.isInteger(end)) return [];
			if (start! < 0 || end! <= start! || end! > text.length) return [];
			if (cuts(text, start!) || cuts(text, end!)) return [];
			// A suggestion would take the picture or the unchecked text in the finding away.
			const whole = !text.slice(start, end).includes(NOT_CHECKED);
			return [
				{
					start: start!,
					end: end!,
					kind: kind === 'spelling' ? ('spelling' as const) : ('grammar' as const),
					suggestions: whole ? suggestionsOf(finding?.suggestions) : [],
					message: textOf(finding?.message),
					rule: textOf(finding?.rule),
				},
			];
		})
		.sort((a, b) => a.start - b.start);
}

/** Answers by text, the oldest let go when there are too many. */
export class Answers<T> {
	readonly #answers = new Map<string, T>();
	/** Counts the times answers were let go: what was complete before may not be any more. */
	lost = 0;
	constructor(private readonly limit: number) {}

	static key(language: string, text: string): string {
		return `${language}\n${text}`;
	}
	get(key: string): T | undefined {
		return this.#answers.get(key);
	}
	set(key: string, answer: T): void {
		this.#answers.set(key, answer);
		if (this.#answers.size <= this.limit) return;
		const [oldest] = this.#answers.keys();
		if (oldest !== undefined) this.#answers.delete(oldest);
		this.lost++;
	}
	clear(): void {
		this.#answers.clear();
		this.lost++;
	}
}
