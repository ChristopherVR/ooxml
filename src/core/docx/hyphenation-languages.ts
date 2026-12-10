// The languages automatic hyphenation has patterns for. A leaf module, so the layout bundle can ask
// without pulling in the lazy pattern loaders of word-hyphenation.ts.

/** Whether automatic hyphenation has patterns for runs in `language` (English and French). */
export function hasHyphenationPatterns(language: string | undefined): boolean {
	return !language || /^(?:en|fr)(?:-|$)/iu.test(language);
}
