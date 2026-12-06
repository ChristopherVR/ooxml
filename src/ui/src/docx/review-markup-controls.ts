// Word's Show Markup menu (Formatting, Specific People) and the Accept and Reject menus' "All
// Changes Shown" and formatting-only commands on the Review tab.
import type { EditorView } from 'prosemirror-view';
import type { RevisionFilter } from 'ooxml-core/docx';
import { collectRevisionRanges } from 'ooxml-core/docx/ui';
import { DEFAULT_REVIEW_MARKUP, type ReviewMarkup } from './review-balloons';
import { menuSelect } from './ribbon-parts';

const ALL_REVIEWERS = 'all-reviewers';
const AUTHOR = 'author:';

/** The Show Markup menu: Formatting, All reviewers and each reviewer, filled in as changes come. */
export function createShowMarkupMenu(): HTMLElement {
	const menu = menuSelect(
		'Show markup',
		'markup',
		[
			['formatting', 'Formatting'],
			[ALL_REVIEWERS, 'All reviewers'],
		],
		(value) => ({ type: 'reviewMarkup', value }),
		{ momentary: true },
	);
	menu.querySelector('select')?.setAttribute('data-review-markup-control', '');
	return menu;
}

/** The Accept or Reject menu: all changes shown, and only the formatting changes. */
export function createResolveMenu(mode: 'accept' | 'reject'): HTMLElement {
	const accept = mode === 'accept';
	return menuSelect(
		accept ? 'Accept options' : 'Reject options',
		accept ? 'accept' : 'reject',
		accept
			? [
					['acceptShown', 'Accept all changes shown'],
					['acceptFormatting', 'Accept all formatting'],
				]
			: [
					['rejectShown', 'Reject all changes shown'],
					['rejectFormatting', 'Reject all formatting'],
				],
		(value) => ({
			type: 'review',
			key: value as 'acceptShown' | 'acceptFormatting' | 'rejectShown' | 'rejectFormatting',
		}),
		{ momentary: true, compact: true },
	);
}

/** The markup after choosing `value` in the Show Markup menu among `authors`. */
export function toggleReviewMarkup(
	markup: ReviewMarkup,
	value: string,
	authors: readonly string[],
): ReviewMarkup {
	if (value === 'formatting') return { ...markup, formatting: !markup.formatting };
	if (value === ALL_REVIEWERS)
		return { ...markup, hiddenAuthors: markup.hiddenAuthors.length ? [] : [...authors] };
	if (!value.startsWith(AUTHOR)) return markup;
	const author = value.slice(AUTHOR.length);
	const hidden = markup.hiddenAuthors.includes(author)
		? markup.hiddenAuthors.filter((name) => name !== author)
		: [...markup.hiddenAuthors, author];
	return { ...markup, hiddenAuthors: hidden };
}

/** The reviewers of the changes in `view`, in document order. */
export const reviewersOf = (view: EditorView): string[] => [
	...new Set(collectRevisionRanges(view.state.doc).map((range) => range.author)),
];

/** The changes "All Changes Shown" resolves: the shown reviewers and kinds of change. */
export function shownChanges(markup: ReviewMarkup, authors: readonly string[]): RevisionFilter {
	return {
		...(markup.hiddenAuthors.length && {
			authors: authors.filter((author) => !markup.hiddenAuthors.includes(author)),
		}),
		...(!markup.formatting && { formatting: false }),
	};
}

/** Marks the shown items of the Show Markup menu and lists the reviewers of the document. */
export function syncShowMarkupMenu(
	toolbar: HTMLElement,
	authors: readonly string[],
	markup: ReviewMarkup = DEFAULT_REVIEW_MARKUP,
): void {
	const select = toolbar.querySelector<HTMLSelectElement>('[data-review-markup-control]');
	if (!select) return;
	const listed = [...select.options].filter((option) => option.value.startsWith(AUTHOR));
	if (listed.map((option) => option.value.slice(AUTHOR.length)).join('\n') !== authors.join('\n')) {
		listed.forEach((option) => option.remove());
		for (const author of authors) {
			const option = document.createElement('option');
			option.value = `${AUTHOR}${author}`;
			option.textContent = author;
			select.append(option);
		}
	}
	for (const option of select.options) {
		const shown =
			option.value === 'formatting'
				? markup.formatting
				: option.value === ALL_REVIEWERS
					? !markup.hiddenAuthors.length
					: !markup.hiddenAuthors.includes(option.value.slice(AUTHOR.length));
		option.dataset.checked = String(shown);
		// A native option has no check box: the label carries the mark, the text stays translatable.
		option.label = `${shown ? '✓ ' : ' '}${option.textContent ?? ''}`;
	}
	select.selectedIndex = -1;
}
