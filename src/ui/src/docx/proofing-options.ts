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
	/** `w:hideGrammaticalErrors`; only a grammar service of the host marks any. */
	hideGrammaticalErrors?: boolean;
}

export const isDocumentProofingKey = (key: string): key is keyof DocumentProofingOptions =>
	key === 'hideSpellingErrors' || key === 'hideGrammaticalErrors';

export function isWordProofingKey(key: string): key is keyof WordProofingOptions {
	return Object.hasOwn(WORD_PROOFING_DEFAULTS, key);
}
