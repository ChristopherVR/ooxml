// Host-supplied proofing providers for Spelling, Thesaurus and Translate. Core and the
// editors ship no dictionary and make no network request: a host that wants these commands passes
// its own providers (a local dictionary, a service it runs or chooses) in
// `customization.proofing`; without one the commands are disabled with a reason. Text only leaves
// the editor for the provider the host configured, and only after the user starts the command.

/** Review > Spelling. */
export interface SpellingProvider {
	/**
	 * The words of `words` that are not in the dictionary, each with its suggestions (best first).
	 * Words the dictionary knows are left out of the result.
	 */
	check(
		words: readonly string[],
		options?: { language?: string; signal?: AbortSignal },
	): Promise<Readonly<Record<string, readonly string[]>>>;
	/** Adds `word` to the user's dictionary so later checks accept it. */
	addWord?(word: string, language?: string): void | Promise<void>;
	/**
	 * The words the user added, for the Custom Dictionary dialog. The provider keeps them: the
	 * editors store no dictionary. Without this method the dialog is not offered.
	 */
	userWords?(language?: string): readonly string[] | Promise<readonly string[]>;
	/** Takes `word` out of the user's dictionary again. */
	removeWord?(word: string, language?: string): void | Promise<void>;
}

/** Review > Thesaurus. */
export interface ThesaurusProvider {
	/** Synonyms of `word`, best first. */
	lookup(
		word: string,
		options?: { language?: string; signal?: AbortSignal },
	): Promise<readonly string[]>;
}

/** Review > Translate. */
export interface TranslationProvider {
	/** The target languages offered, as BCP 47 tags with display names. */
	languages: readonly { code: string; name: string }[];
	translate(
		text: string,
		options: { to: string; from?: string; signal?: AbortSignal },
	): Promise<string>;
}

export interface ProofingProviders {
	spelling?: SpellingProvider;
	thesaurus?: ThesaurusProvider;
	translation?: TranslationProvider;
	/** Proofing language (BCP 47); defaults to the editor locale. */
	language?: string;
}
