import { compatibilityProfile } from './compatibility';
import type { DocumentModel } from './model';
import type { HyphenationDictionary } from '../text/hyphenation';

let modernDictionary: Promise<HyphenationDictionary | undefined> | undefined;
let legacyDictionary: Promise<HyphenationDictionary | undefined> | undefined;

/** Whether automatic hyphenation has patterns for runs in `language` (English and French). */
export function hasHyphenationPatterns(language: string | undefined): boolean {
	return !language || /^(?:en|fr)(?:-|$)/iu.test(language);
}

/**
 * Load Word's hyphenation data only when automatic hyphenation is in use: French patterns for
 * runs in French in every compatibility mode, and US English patterns in modern documents (older
 * modes keep the built-in English syllable rules, as before).
 */
export function loadWordHyphenation(
	model: Pick<DocumentModel, 'autoHyphenation' | 'compatibilityMode'>,
): Promise<HyphenationDictionary | undefined> | undefined {
	if (!model.autoHyphenation) return undefined;
	const modern = compatibilityProfile(model).generation === 'modern';
	return modern
		? (modernDictionary ??= load(true, () => (modernDictionary = undefined)))
		: (legacyDictionary ??= load(false, () => (legacyDictionary = undefined)));
}

function load(modern: boolean, reset: () => void): Promise<HyphenationDictionary | undefined> {
	return Promise.all([import('../text/hyphenation-english'), import('../text/hyphenation-french')])
		.then(
			([english, french]): HyphenationDictionary =>
				(word, leftMin, rightMin, language) =>
					language && /^fr(?:-|$)/iu.test(language)
						? french.frenchHyphenation(word, leftMin, rightMin)
						: modern
							? english.americanEnglishHyphenation(word, leftMin, rightMin)
							: undefined,
		)
		.catch(() => {
			reset();
			return undefined;
		});
}
