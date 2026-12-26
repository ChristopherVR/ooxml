// Checking a document while people write in it, with the services of the host. The editor says
// which paragraphs it has and draws the marks; this decides what is asked, when, and what of it
// still holds.
import type { ProofingFinding, ProofingProviders } from '../embedding/proofing';
import { spellingTokens } from '../text/spelling-tokens';
import { Answers, readFindings, readWords } from './answers';
import { atWord, carryRanges } from './carry';
import { Lane } from './lane';
import {
	readParagraph,
	type PassagePart,
	type ProofingParagraph,
	type ReadParagraph,
} from './paragraph';

/** A finding in the text as it is now. */
export interface ProofingMark {
	readonly paragraph: string;
	/** Its range in the editor's positions. */
	readonly from: number;
	readonly to: number;
	readonly kind: ProofingFinding['kind'];
	/** The marked text. */
	readonly text: string;
	readonly language: string;
	readonly suggestions: readonly string[];
	readonly message?: string | undefined;
	readonly rule?: string | undefined;
	/** Its range in the paragraph's text. */
	readonly start: number;
	readonly end: number;
}

export interface ProofingCheckerOptions {
	readonly providers: ProofingProviders;
	/** The language of text that names none. */
	readonly language: string;
	/**
	 * The document's paragraphs in the order to check them: those on screen first. The same object
	 * for a paragraph that did not change saves reading it again.
	 */
	paragraphs(): Iterable<ProofingParagraph>;
	/** Where the user is typing. The word there is left alone until the caret moves away from it. */
	typing?(): { readonly paragraph: string; readonly at: number } | undefined;
	/** What the document hides (Hide spelling errors, Hide grammar errors): not asked for either. */
	hidden?(): { readonly spelling?: boolean; readonly grammar?: boolean };
	/** False for a word to pass over without asking (Ignore words that contain numbers). */
	checks?(word: string): boolean;
	/** The marks changed. */
	changed(): void;
}

export interface ProofingChecker {
	/** The text, the caret or what is on screen changed: looks again after a pause. */
	update(): void;
	/** What to mark in a paragraph, in order and without overlaps. */
	marks(paragraph: ProofingParagraph): readonly ProofingMark[];
	/** Leaves this one place alone while its text stays. */
	ignore(mark: ProofingMark): void;
	/** Leaves the word alone, or everything the rule finds, in this document until it closes. */
	ignoreAll(mark: ProofingMark): void;
	/** Whether the word can go to the user's dictionary. */
	canAdd(mark: ProofingMark): boolean;
	/** Adds the word to the user's dictionary; rejects when the service refuses. */
	add(mark: ProofingMark): Promise<void>;
	/** The words passed over with Ignore All, for the Spelling dialog to share. */
	readonly ignoredWords: Set<string>;
	/** The dictionary or the ignored words changed elsewhere: asks again. */
	refresh(): void;
	/**
	 * The document closed, or the user turned the check off: ends the requests that are out. The next
	 * `update()` goes on with what is known.
	 */
	stop(): void;
}

/** A pause in typing before anything is asked. */
const PAUSE_MS = 600;
const WORDS = 100;
const PASSAGES = 6;
/** Characters of the passages asked together; a longer passage goes alone, up to the limit. */
const BATCH_TEXT = 4_000;
const PASSAGE_TEXT = 20_000;
/** Passages looked at in one document. The answers kept hold twice as many. */
const DOCUMENT_PASSAGES = 10_000;
/** These scripts do not put spaces between words, so a list of words cannot be checked. */
const UNSPACED =
	/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;

interface Word {
	readonly word: string;
	readonly start: number;
	readonly end: number;
	readonly key: string;
	readonly language: string;
}
interface Known extends ReadParagraph {
	readonly words: readonly Word[];
	readonly keys: readonly string[];
}
interface Kept {
	text: string;
	/** What the grammar service last found in the paragraph, moved along with the edits since. */
	findings: ProofingFinding[];
	ignored: { start: number; end: number }[];
}

const ruleOf = (rule: string | undefined, text: string): string =>
	rule === undefined ? `text:${text}` : `rule:${rule}`;

export function createProofingChecker(options: ProofingCheckerOptions): ProofingChecker {
	const { providers, language } = options;
	const words = new Answers<readonly string[] | null>(100_000);
	const passages = new Answers<readonly ProofingFinding[]>(2 * DOCUMENT_PASSAGES);
	const read = new WeakMap<ProofingParagraph, Known>();
	const kept = new Map<string, Kept>();
	const ignoredWords = new Set<string>();
	const ignoredRules = new Set<string>();
	const added = new Set<string>();

	const know = (paragraph: ProofingParagraph): Known => {
		let known = read.get(paragraph);
		if (!known) {
			const text = readParagraph(paragraph, language);
			known = {
				...text,
				keys: text.passages.map((part) => Answers.key(part.language, part.text)),
				words: text.passages.flatMap((part) =>
					spellingTokens(part.text)
						.filter(({ word }) => !UNSPACED.test(word) && options.checks?.(word) !== false)
						.map(({ word, start }) => ({
							word,
							start: part.start + start,
							end: part.start + start + word.length,
							key: Answers.key(part.language, word),
							language: part.language,
						})),
				),
			};
			read.set(paragraph, known);
		}
		return known;
	};

	/** What is known of a paragraph from before, for its text now. */
	const keep = (id: string, text: string): Kept => {
		let entry = kept.get(id);
		if (!entry) kept.set(id, (entry = { text, findings: [], ignored: [] }));
		if (entry.text !== text) {
			entry.findings = carryRanges(entry.text, text, entry.findings);
			entry.ignored = carryRanges(entry.text, text, entry.ignored);
			entry.text = text;
		}
		return entry;
	};

	/** The caret's index in the paragraph's text while a word is typed there. */
	const typedAt = (paragraph: ProofingParagraph, known: Known): number | undefined => {
		const typing = options.typing?.();
		if (typing?.paragraph !== paragraph.id) return undefined;
		for (let index = 0; index <= known.text.length; index++) {
			const here =
				known.place(index) === typing.at || (index > 0 && known.place(index - 1) + 1 === typing.at);
			if (here && atWord(known.text, index, true)) return index;
		}
		return undefined;
	};
	const holds = (range: { start: number; end: number }, index: number | undefined): boolean =>
		index !== undefined && range.start <= index && index <= range.end;
	const endOf = (part: PassagePart) => ({
		start: part.start,
		end: part.start + part.text.length,
	});

	/** Walks the document once for one service; `take` collects what has no answer yet. */
	const walker = (kind: ProofingFinding['kind'], asked: boolean) => {
		let walk: Iterator<ProofingParagraph> | undefined;
		return {
			restart: () => (walk = undefined),
			collect(take: (known: Known, typed: number | undefined) => boolean): void {
				if (!asked || options.hidden?.()[kind]) return;
				walk ??= options.paragraphs()[Symbol.iterator]();
				for (let step = walk.next(); !step.done; step = walk.next()) {
					const known = know(step.value);
					if (!take(known, typedAt(step.value, known))) return;
				}
			},
		};
	};

	const spelling = walker('spelling', Boolean(providers.spelling));
	let left: Word[] = [];
	const wordLane = new Lane<{ language: string; words: string[] }>({
		next() {
			const batch = new Set<string>();
			let own: string | undefined;
			const later: Word[] = [];
			const take = (word: Word) => {
				if (words.get(word.key) !== undefined || batch.has(word.word)) return;
				own ??= word.language;
				if (word.language === own && batch.size < WORDS) batch.add(word.word);
				else later.push(word);
			};
			left.forEach(take);
			if (batch.size < WORDS)
				spelling.collect((known, typed) => {
					for (const word of known.words) if (!holds(word, typed)) take(word);
					return batch.size < WORDS && later.length < WORDS;
				});
			left = later;
			return own === undefined || !batch.size ? undefined : { language: own, words: [...batch] };
		},
		ask: (batch, signal) =>
			providers.spelling!.check(batch.words, { language: batch.language, signal }),
		answered(batch, answer) {
			const answers = readWords(batch.words, answer);
			batch.words.forEach((word, index) =>
				words.set(Answers.key(batch.language, word), answers[index] ?? null),
			);
			if (answers.some(Boolean)) options.changed();
		},
		restart() {
			left = [];
			spelling.restart();
		},
	});

	const grammar = walker('grammar', Boolean(providers.grammar));
	let looked = 0;
	const passageLane = new Lane<PassagePart[]>({
		next() {
			const batch = new Map<string, PassagePart>();
			let size = 0;
			grammar.collect((known, typed) => {
				known.passages.forEach((part, index) => {
					const key = known.keys[index]!;
					if (passages.get(key) !== undefined || holds(endOf(part), typed)) return;
					if (part.text.length > PASSAGE_TEXT || !/\p{L}/u.test(part.text)) return;
					batch.set(key, part);
					size += part.text.length;
				});
				looked += known.passages.length;
				return batch.size < PASSAGES && size < BATCH_TEXT && looked < DOCUMENT_PASSAGES;
			});
			return batch.size ? [...batch.values()] : undefined;
		},
		ask: (batch, signal) =>
			providers.grammar!.check(
				batch.map((part) => ({ text: part.text, language: part.language })),
				{ signal },
			),
		answered(batch, answer) {
			const answers = Array.isArray(answer) ? (answer as unknown[]) : [];
			batch.forEach((part, index) =>
				passages.set(
					Answers.key(part.language, part.text),
					readFindings(part.text, answers[index]),
				),
			);
			// An answer without findings can still take marks away.
			options.changed();
		},
		restart() {
			looked = 0;
			grammar.restart();
		},
	});

	const start = (delay: number): void => {
		wordLane.update(delay);
		passageLane.update(delay);
	};

	/** What the grammar service said of the paragraph; for a text it has not seen, what stays true. */
	const inContext = (known: Known, entry: Kept): readonly ProofingFinding[] => {
		entry.findings = known.passages.flatMap((part, index) => {
			const answer = passages.get(known.keys[index]!);
			const { start: from, end } = endOf(part);
			if (!answer) return entry.findings.filter((old) => old.start >= from && old.end <= end);
			return answer.map((found) => ({
				...found,
				start: from + found.start,
				end: from + found.end,
			}));
		});
		return entry.findings;
	};

	return {
		ignoredWords,
		update: () => start(PAUSE_MS),
		marks(paragraph) {
			const known = know(paragraph);
			const entry = keep(paragraph.id, known.text);
			const hidden = options.hidden?.() ?? {};
			const typed = typedAt(paragraph, known);
			const found: (ProofingFinding & { language: string })[] = [];
			if (!hidden.spelling)
				for (const word of known.words) {
					const suggestions = words.get(word.key);
					if (suggestions) found.push({ ...word, kind: 'spelling', suggestions });
				}
			for (const finding of providers.grammar ? inContext(known, entry) : [])
				if (
					!hidden[finding.kind] &&
					!found.some((other) => other.start < finding.end && finding.start < other.end)
				)
					found.push({
						...finding,
						language:
							known.passages.filter((part) => part.start <= finding.start).at(-1)?.language ??
							language,
					});
			return found
				.filter((finding) => {
					const text = known.text.slice(finding.start, finding.end);
					if (finding.kind === 'spelling' ? ignoredWords.has(text) || added.has(text) : false)
						return false;
					if (finding.kind === 'grammar' && ignoredRules.has(ruleOf(finding.rule, text)))
						return false;
					return (
						!holds(finding, typed) &&
						!entry.ignored.some(
							(place) => place.start === finding.start && place.end === finding.end,
						)
					);
				})
				.sort((a, b) => a.start - b.start)
				.map(({ start: first, end, kind, suggestions, message, rule, language: own }) => ({
					paragraph: paragraph.id,
					from: known.place(first),
					to: known.place(end - 1) + 1,
					kind,
					text: known.text.slice(first, end),
					language: own,
					suggestions: suggestions ?? [],
					message,
					rule,
					start: first,
					end,
				}));
		},
		ignore(mark) {
			kept.get(mark.paragraph)?.ignored.push({ start: mark.start, end: mark.end });
			options.changed();
		},
		ignoreAll(mark) {
			if (mark.kind === 'spelling') ignoredWords.add(mark.text);
			else ignoredRules.add(ruleOf(mark.rule, mark.text));
			options.changed();
		},
		canAdd: (mark) => mark.kind === 'spelling' && Boolean(providers.spelling?.addWord),
		async add(mark) {
			await providers.spelling?.addWord?.(mark.text, mark.language);
			added.add(mark.text);
			options.changed();
		},
		refresh() {
			words.clear();
			passages.clear();
			added.clear();
			options.changed();
			start(0);
		},
		stop() {
			wordLane.stop();
			passageLane.stop();
		},
	};
}
