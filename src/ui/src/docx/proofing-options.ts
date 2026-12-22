import type { AutoCorrectOptions } from 'ooxml-core/docx';

export type WordProofingOptions = Required<AutoCorrectOptions> & { spellCheck: boolean };

export const WORD_PROOFING_DEFAULTS: Readonly<WordProofingOptions> = {
	spellCheck: true,
	smartQuotes: true,
	autoLists: true,
	dashes: true,
	fractions: true,
	symbols: true,
	commonTypos: true,
};

/** Options > Proofing > Exceptions for this document: kept in the file, not in the editor. */
export interface DocumentProofingOptions {
	/** `w:hideSpellingErrors`. */
	hideSpellingErrors?: boolean;
	/** `w:hideGrammaticalErrors`; nothing here checks grammar, so it only reaches the saved file. */
	hideGrammaticalErrors?: boolean;
}

export const isDocumentProofingKey = (key: string): key is keyof DocumentProofingOptions =>
	key === 'hideSpellingErrors' || key === 'hideGrammaticalErrors';

export function isWordProofingKey(key: string): key is keyof WordProofingOptions {
	return Object.hasOwn(WORD_PROOFING_DEFAULTS, key);
}
