import { compatibilityProfile } from './compatibility';
import type { DocumentModel } from './model';
import type { HyphenationDictionary } from '../text/hyphenation';

let englishDictionary: Promise<HyphenationDictionary | undefined> | undefined;

/** Load Word's modern English hyphenation data only when automatic hyphenation is in use. */
export function loadWordHyphenation(
	model: Pick<DocumentModel, 'autoHyphenation' | 'compatibilityMode'>,
): Promise<HyphenationDictionary | undefined> | undefined {
	if (!model.autoHyphenation || compatibilityProfile(model).generation !== 'modern')
		return undefined;
	return (englishDictionary ??= import('../text/hyphenation-english')
		.then((module) => module.americanEnglishHyphenation)
		.catch(() => {
			englishDictionary = undefined;
			return undefined;
		}));
}
