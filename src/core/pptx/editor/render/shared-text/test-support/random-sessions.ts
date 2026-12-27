/** Random sessions of people who all write in one text, and what must hold when they are over. */
import { meet, type Person, room } from './shared-people';

const START = 'alpha beta 150 gamma\ndelta 2024 epsilon';
const wordsOf = (text: string): string[] => text.split(/[\s\u200b]+/u).filter(Boolean);

export interface SessionOptions {
	people?: number;
	/** How often somebody types letter by letter, and does not write the whole text at once. */
	typing?: number;
	undo?: boolean;
	steps?: number;
	/** Those with a released version. */
	released?: readonly number[];
}

export interface SessionResult {
	texts: string[];
	/** Words that nobody wrote. */
	torn: string[];
	doubled: string[];
	/** Words that are gone although nobody took them out, or changed them or what they replaced. */
	missing: string[];
}

export function runSession(seed: number, options: SessionOptions = {}): SessionResult {
	const { people: count = 2, typing = 0.5, undo = false, steps = 24, released = [] } = options;
	let state = seed * 7919;
	const below = (limit: number): number => {
		state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
		return (state >> 8) % limit;
	};
	const people = room(START, count, released);
	const known = new Set(wordsOf(START));
	const typed = new Set(known);
	const touchedBy = new Map<string, Set<number>>();
	/** What a new word was put in place of. */
	const versionOf = new Map<string, string>();
	const touch = (who: number, had: readonly string[], has: readonly string[]): void => {
		for (const word of had.filter((item) => !has.includes(item))) {
			touchedBy.set(word, (touchedBy.get(word) ?? new Set()).add(who));
		}
	};
	let made = 0;

	const write = (person: Person, who: number, from: number, to: number, letters: string): void => {
		const { text } = person;
		const next = text.slice(0, from) + letters + text.slice(to);
		const [had, has] = [wordsOf(text), wordsOf(next)];
		touch(who, had, has);
		has.forEach((word) => known.add(word));
		const isTyped = letters.trim() !== '' && !letters.includes('\n') && below(100) < typing * 100;
		if (isTyped && person.body.toString() === text && !released.includes(who)) {
			person.type(from, letters, to - from);
		} else {
			person.publish(next);
		}
	};
	const act = (who: number): void => {
		const person = people[who]!;
		const { text } = person;
		const words = [...text.matchAll(/\S+/gu)];
		const word = words[below(words.length)];
		if (!word) {
			return;
		}
		const [start, end] = [word.index, word.index + word[0].length];
		const fresh = `${'abc'.charAt(who)}${'xyz'.charAt(below(3))}${++made}q`;
		const kind = below(undo ? 7 : 6);
		if (kind < 3) {
			typed.add(fresh);
		}
		if (kind < 2) {
			write(person, who, end, end, ` ${fresh}`);
		} else if (kind === 2) {
			versionOf.set(fresh, word[0]);
			write(person, who, start, end, fresh);
		} else if (kind === 3 && words.length > 3) {
			write(person, who, start, text.charAt(end) === ' ' ? end + 1 : end, '');
		} else if (kind === 4) {
			write(person, who, start, start, '\n');
		} else if (kind === 5 && text.includes('\n')) {
			const at = text.indexOf('\n');
			write(person, who, at, at + 1, ' ');
		} else if (kind === 6) {
			const had = wordsOf(text);
			person.undo();
			touch(who, had, wordsOf(person.text));
		}
	};

	for (let step = 0; step < steps; step++) {
		act(below(count));
		if (below(6) === 0) {
			meet(...people);
		} else if (below(4) === 0) {
			meet(people[below(count)]!, people[below(count)]!);
		}
	}
	people.forEach((person) => person.finish());
	meet(...people);
	const texts = people.map(({ text }) => text);
	const words = wordsOf(texts[0]!);
	// Of two versions of one word only one stays, and its author may have changed or deleted that.
	const isExplained = (word: string): boolean => {
		const old = versionOf.get(word);
		return (
			touchedBy.has(word) ||
			(old !== undefined && ((touchedBy.get(old)?.size ?? 0) > 1 || isExplained(old)))
		);
	};
	people.forEach((person) => person.leave());
	return {
		texts,
		torn: words.filter((word) => !known.has(word)),
		doubled: words.filter((word, index) => words.indexOf(word) !== index),
		missing: [...typed].filter((word) => !isExplained(word) && !words.includes(word)),
	};
}
