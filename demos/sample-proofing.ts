import type { ProofingFinding, ProofingProviders } from '../src/core/embedding/proofing';

/**
 * A proofing service for the demos (`?proofing=1`) that runs in the page and sends nothing. It knows
 * a few common mistakes, enough to see the marks and the menu: it is no dictionary and no grammar
 * checker. A real host connects its own service in the same shape.
 */
const MISTAKES: Readonly<Record<string, readonly string[]>> = {
	accomodate: ['accommodate'],
	definately: ['definitely'],
	langauge: ['language'],
	occured: ['occurred'],
	parapraph: ['paragraph'],
	recieve: ['receive'],
	seperate: ['separate', 'desperate'],
	teh: ['the', 'ten', 'tea'],
	thier: ['their', 'thief'],
	untill: ['until'],
	wich: ['which', 'witch', 'wish'],
	contoso: [],
};

interface Rule {
	readonly rule: string;
	readonly pattern: RegExp;
	readonly message: string;
	readonly suggest: (found: RegExpExecArray) => string;
}
const RULES: readonly Rule[] = [
	{
		rule: 'repeated-word',
		pattern: /\b(\p{L}+)\s+\1\b/giu,
		message: 'Repeated word',
		suggest: ([, word]) => word!,
	},
	{
		rule: 'could-have',
		pattern: /\b(could|should|would) of\b/gi,
		message: 'Use "have" after this verb',
		suggest: ([, verb]) => `${verb} have`,
	},
	{
		rule: 'agreement',
		pattern: /\b(he|she|it) (go|do|have)\b/gi,
		message: 'The verb does not agree with its subject',
		suggest: ([, subject, verb]) =>
			`${subject} ${{ go: 'goes', do: 'does', have: 'has' }[verb!.toLowerCase()]}`,
	},
];

const english = (language: string | undefined): boolean => /^en\b/i.test(language ?? 'en');

const matchCase = (word: string, suggestion: string): string =>
	word[0] === word[0]!.toUpperCase()
		? suggestion[0]!.toUpperCase() + suggestion.slice(1)
		: suggestion;

export function sampleProofing(): ProofingProviders {
	/** The user's dictionary; it lasts as long as the page. */
	const added = new Set<string>();
	return {
		asYouType: true,
		spelling: {
			check: async (words, options) =>
				Object.fromEntries(
					words.flatMap((word) => {
						const name = word.toLowerCase();
						const known = Object.hasOwn(MISTAKES, name) && MISTAKES[name];
						if (!known || added.has(word) || !english(options?.language)) return [];
						return [[word, known.map((suggestion) => matchCase(word, suggestion))]];
					}),
				),
			addWord: (word) => void added.add(word),
			removeWord: (word) => void added.delete(word),
			userWords: () => [...added],
		},
		grammar: {
			check: async (passages) =>
				passages.map(({ text, language }) =>
					english(language)
						? RULES.flatMap(({ rule, pattern, message, suggest }) =>
								[...text.matchAll(pattern)].map((found): ProofingFinding => ({
									start: found.index,
									end: found.index + found[0].length,
									kind: 'grammar',
									message,
									rule,
									suggestions: [suggest(found)],
								})),
							)
						: [],
				),
		},
	};
}

/** Text with mistakes the sample service knows. */
export const SAMPLE_MISTAKES =
	'We recieve teh first draft on Monday. She go through it with the the editors, who could of asked for more time.';

export const wantsSampleProofing = (): boolean =>
	new URLSearchParams(location.search).get('proofing') === '1';
