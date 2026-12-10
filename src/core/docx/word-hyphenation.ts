import { compatibilityProfile } from './compatibility';
import type { DocumentModel } from './model';
import type { HyphenationDictionary } from '../text/hyphenation';

/** Whether automatic hyphenation has patterns for runs in `language` (English and French). */
export function hasHyphenationPatterns(language: string | undefined): boolean {
	return !language || /^(?:en|fr)(?:-|$)/iu.test(language);
}

const isFrench = (language: string | undefined) => !!language && /^fr(?:-|$)/iu.test(language);

/** One pattern set, loaded once; a failed load is retried by the next request. */
function lazyPatterns(
	load: () => Promise<HyphenationDictionary>,
): () => Promise<HyphenationDictionary | undefined> {
	let pending: Promise<HyphenationDictionary | undefined> | undefined;
	return () =>
		(pending ??= load().catch(() => {
			pending = undefined;
			return undefined;
		}));
}

const englishPatterns = lazyPatterns(() =>
	import('../text/hyphenation-english').then((module) => module.americanEnglishHyphenation),
);
const frenchPatterns = lazyPatterns(() =>
	import('../text/hyphenation-french').then((module) => module.frenchHyphenation),
);

let modernDictionary: Promise<HyphenationDictionary | undefined> | undefined;
let legacyDictionary: Promise<HyphenationDictionary | undefined> | undefined;

/**
 * Load Word's hyphenation data only when automatic hyphenation is in use: French patterns for
 * runs in French in every compatibility mode, and US English patterns in modern documents only
 * (older modes keep the built-in English syllable rules, as before). Each set loads on its own: a
 * French set that fails to load leaves English hyphenation as it was and French unhyphenated, as
 * French has no syllable rules to fall back on.
 */
export function loadWordHyphenation(
	model: Pick<DocumentModel, 'autoHyphenation' | 'compatibilityMode'>,
): Promise<HyphenationDictionary | undefined> | undefined {
	if (!model.autoHyphenation) return undefined;
	if (compatibilityProfile(model).generation === 'modern')
		return (modernDictionary ??= Promise.all([englishPatterns(), frenchPatterns()]).then(
			([english, french]) => {
				if (!english || !french) modernDictionary = undefined;
				return combine(english, french);
			},
		));
	return (legacyDictionary ??= frenchPatterns().then((french) => {
		if (!french) legacyDictionary = undefined;
		return combine(undefined, french);
	}));
}

/** One dictionary that sends French words to the French set and others to the English one. */
function combine(
	english: HyphenationDictionary | undefined,
	french: HyphenationDictionary | undefined,
): HyphenationDictionary | undefined {
	if (!english && !french) return undefined;
	return (word, leftMin, rightMin, language) =>
		isFrench(language)
			? french
				? french(word, leftMin, rightMin)
				: []
			: english?.(word, leftMin, rightMin);
}
