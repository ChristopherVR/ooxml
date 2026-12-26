// What a host's proofing services answered, which may be anything, and what is kept of it.
import type { ProofingFinding } from '../embedding/proofing';

/** Suggestions kept of one finding, and findings of one passage. */
const SUGGESTIONS = 8;
const FINDINGS = 100;
const MESSAGE = 300;

const suggestionsOf = (answer: unknown): string[] =>
	Array.isArray(answer)
		? answer
				.filter((text): text is string => typeof text === 'string' && text.trim() !== '')
				.slice(0, SUGGESTIONS)
		: [];

const textOf = (answer: unknown): string | undefined =>
	typeof answer === 'string' && answer ? answer.slice(0, MESSAGE) : undefined;

/** The suggestions for each of `words` the service does not know; the others are correct. */
export function readWords(words: readonly string[], answer: unknown): (readonly string[] | null)[] {
	const found = new Map(Object.entries((answer ?? {}) as Record<string, unknown>));
	return words.map((word) => (found.has(word) ? suggestionsOf(found.get(word)) : null));
}

/** The findings of a passage that name a part of its text, in order. */
export function readFindings(text: string, answer: unknown): ProofingFinding[] {
	if (!Array.isArray(answer)) return [];
	return (answer as (Partial<ProofingFinding> | null)[])
		.slice(0, FINDINGS)
		.flatMap((finding) => {
			const { start, end, kind } = finding ?? {};
			if (!Number.isInteger(start) || !Number.isInteger(end)) return [];
			if (start! < 0 || end! <= start! || end! > text.length) return [];
			return [
				{
					start: start!,
					end: end!,
					kind: kind === 'spelling' ? ('spelling' as const) : ('grammar' as const),
					suggestions: suggestionsOf(finding?.suggestions),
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
	}
	clear(): void {
		this.#answers.clear();
	}
}
