// Host-supplied proofing providers for Spelling, Thesaurus and Translate. Core and the
// editors ship no dictionary and make no network request: a host that wants these commands passes
// its own providers (a local dictionary, a service it runs or chooses) in
// `customization.proofing`; without one the commands are disabled with a reason. Text only leaves
// the editor for the provider the host configured, and only after the user starts a command, unless
// the host also sets `asYouType`: then what is written is checked while people type.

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

/** Text to look through in one language: a paragraph, or the part of one in that language. */
export interface ProofingPassage {
	/** U+FFFC stands for whatever is not checked: a picture, a field, text marked Do not check. */
	readonly text: string;
	/** BCP 47. */
	readonly language: string;
}

/** Something to look at in a passage. */
export interface ProofingFinding {
	/** The first character, in UTF-16 units of the passage's text. */
	readonly start: number;
	/** One past the last character. */
	readonly end: number;
	readonly kind: 'spelling' | 'grammar';
	/** What could stand there instead, best first. */
	readonly suggestions?: readonly string[] | undefined;
	/** What is wrong, in a few words and in the reader's language. */
	readonly message?: string | undefined;
	/** Names the rule: Ignore All then leaves out everything this rule finds. */
	readonly rule?: string | undefined;
}

/**
 * Findings in context: grammar, and misspellings only the sentence tells (`their` for `there`).
 * Used only while people type (`asYouType`).
 */
export interface GrammarProvider {
	/** The findings of each passage, in the order of `passages`. */
	check(
		passages: readonly ProofingPassage[],
		options?: { signal?: AbortSignal },
	): Promise<readonly (readonly ProofingFinding[])[]>;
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
	grammar?: GrammarProvider;
	thesaurus?: ThesaurusProvider;
	translation?: TranslationProvider;
	/** Proofing language (BCP 47); defaults to the editor locale. */
	language?: string;
	/**
	 * Marks what `spelling` and `grammar` find in the text, while people type. Off by default: the
	 * whole text of the document then goes to these services without a command, which a host that
	 * only wanted the Spelling dialog did not ask for. The user can still turn it off (File >
	 * Options > Proofing > Check spelling as you type).
	 */
	asYouType?: boolean;
}
