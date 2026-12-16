import type { FindScope, SearchStoryInfo } from './search-controller';
import { translate, translateTemplate, type EditorLocale } from './localization';

/** Find codes for the Special menu, in Word's order: the English label and the code it inserts. */
export const SPECIAL_CODES: ReadonlyArray<readonly [label: string, code: string]> = [
	['Paragraph Mark', '^p'],
	['Tab Character', '^t'],
	['Any Character', '^?'],
	['Any Digit', '^#'],
	['Any Letter', '^$'],
	['Caret Character', '^^'],
	['Manual Line Break', '^l'],
	['Page Break', '^m'],
	['Em Dash', '^+'],
	['En Dash', '^='],
	['Optional Hyphen', '^-'],
	['Nonbreaking Hyphen', '^~'],
	['Nonbreaking Space', '^s'],
	['White Space', '^w'],
];

/** The Find options of More >>, each with its English label. */
export const OPTION_LABELS = [
	['wholeWords', 'Find whole words only'],
	['wildcards', 'Use wildcards'],
	['matchPrefix', 'Match prefix'],
	['matchSuffix', 'Match suffix'],
	['ignorePunctuation', 'Ignore punctuation characters'],
	['ignoreWhitespace', 'Ignore white-space characters'],
] as const;

/** Word disables these options while Use wildcards is on. */
export const WILDCARD_DISABLED = new Set<string>([
	'wholeWords',
	'matchPrefix',
	'matchSuffix',
	'ignorePunctuation',
	'ignoreWhitespace',
]);

const HEADER_FOOTER_NAMES = {
	header: { default: 'Header', first: 'First page header', even: 'Even page header' },
	footer: { default: 'Footer', first: 'First page footer', even: 'Even page footer' },
} as const;

/**
 * A header or footer as Word names it: "First page header", followed by "-Section 2-" when a
 * section is given.
 */
export function headerFooterStoryName(
	locale: EditorLocale,
	kind: 'header' | 'footer',
	slot: 'default' | 'first' | 'even' | undefined,
	sectionIndex?: number,
): string {
	const name = translate(locale, HEADER_FOOTER_NAMES[kind][slot ?? 'default']);
	if (sectionIndex === undefined) return name;
	return `${name} ${translateTemplate(locale, '-Section {section}-', { section: sectionIndex + 1 })}`;
}

/** The story a match is in, as Word names it: "Footnotes", "First page header -Section 2-". */
export function storyLabel(locale: EditorLocale, story: SearchStoryInfo | undefined): string {
	if (!story) return '';
	switch (story.kind) {
		case 'main':
			return translate(locale, 'Main Document');
		case 'footnote':
			return translate(locale, 'Footnotes');
		case 'endnote':
			return translate(locale, 'Endnotes');
		case 'comment':
			return translate(locale, 'Comments');
		case 'textBoxes':
			return translate(locale, 'Text Boxes');
		default:
			return headerFooterStoryName(locale, story.kind, story.slot, story.sectionIndex ?? 0);
	}
}

const SCOPE_NAMES = {
	all: 'Entire document',
	main: 'Main Document',
	headersFooters: 'Headers and Footers',
	comments: 'Comments',
	footnotes: 'Footnotes',
	endnotes: 'Endnotes',
	textBoxes: 'Text Boxes',
} as const satisfies Record<FindScope, string>;

/** A Find In choice by Word's name ("Headers and Footers"); `all` is the entire document. */
export function scopeLabel(locale: EditorLocale, scope: FindScope): string {
	return translate(locale, SCOPE_NAMES[scope]);
}
