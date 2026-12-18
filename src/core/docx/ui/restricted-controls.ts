// Which ribbon controls document protection greys out. The editor's ribbon applies these lists;
// they live here so the policy is one definition next to the guards that enforce it.
import type { EditRestriction } from './edit-restriction';

/** Controls of a restricted document that still work: they read, copy or search, or change nothing. */
export const STAYS_ON: ReadonlySet<string> = new Set([
	'Copy',
	'Select all',
	'Find and replace',
	'Show paragraph marks',
]);

/** Every control of the tabs that edit the document. */
export const EDITING_CONTROLS = ['Home', 'Insert', 'Layout', 'References', 'Mailings', 'Table']
	.map((panel) => `.ribbon-panel[data-panel="${panel}"] :is(button,select,input)`)
	.join();

const NOT_SORT = ':not([data-localearialabel="Sort"],[aria-label="Sort"])';
/** The controls that apply direct formatting (the Font and Paragraph groups), but not Sort. */
export const FORMATTING_CONTROLS = [
	'.ribbon-panel[data-panel="Home"] .ribbon-group:is([data-label="Font"],[data-label="Paragraph"])',
	'.ribbon-panel[data-panel="Layout"] .ribbon-group[data-label="Paragraph"]',
]
	.map((group) => `${group} :is(button,select,input)${NOT_SORT}`)
	.join();

/** The Review commands (English labels) a restriction disables; a read only document takes no comments. */
export const reviewLabelsLocked = (restriction: EditRestriction): string[] => [
	'Track changes',
	'Accept',
	'Reject',
	'Accept all',
	'Reject all',
	...(restriction === 'readOnly' ? ['Add comment', 'Delete comment'] : []),
];
