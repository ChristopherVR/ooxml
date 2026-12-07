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

export function isWordProofingKey(key: string): key is keyof WordProofingOptions {
	return Object.hasOwn(WORD_PROOFING_DEFAULTS, key);
}
