import { compatibilityProfile } from './compatibility';
import type { DocumentModel } from './model';
import type { HyphenationDictionary } from '../text/hyphenation';

let wordDictionary: Promise<HyphenationDictionary | undefined> | undefined;

/** Whether automatic hyphenation has patterns for runs in `language` (English and French). */
export function hasHyphenationPatterns(language: string | undefined): boolean {
	return !language || /^(?:en|fr)(?:-|$)/iu.test(language);
}

/**
 * Load Word's modern hyphenation data only when automatic hyphenation is in use: US English
 * patterns, and French ones for runs whose proofing language is French.
 */
export function loadWordHyphenation(
	model: Pick<DocumentModel, 'autoHyphenation' | 'compatibilityMode'>,
): Promise<HyphenationDictionary | undefined> | undefined {
	if (!model.autoHyphenation || compatibilityProfile(model).generation !== 'modern')
		return undefined;
	return (wordDictionary ??= Promise.all([
		import('../text/hyphenation-english'),
		import('../text/hyphenation-french'),
	])
		.then(
			([english, french]): HyphenationDictionary =>
				(word, leftMin, rightMin, language) =>
					language && /^fr(?:-|$)/iu.test(language)
						? french.frenchHyphenation(word, leftMin, rightMin)
						: english.americanEnglishHyphenation(word, leftMin, rightMin),
		)
		.catch(() => {
			wordDictionary = undefined;
			return undefined;
		}));
}
