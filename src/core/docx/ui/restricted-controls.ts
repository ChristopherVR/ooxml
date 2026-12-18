// Which ribbon controls document protection greys out. The editor's ribbon applies these lists;
// they live here so the policy is one definition next to the guards that enforce it.
import type { DocumentProtection } from '../model';
import { formattingRestricted } from '../style-locks';
import { editRestrictionOf } from './edit-restriction';

/** Controls of a restricted document that still work: they read, copy or search, or change nothing. */
const STAYS_ON: ReadonlySet<string> = new Set([
	'Copy',
	'Select all',
	'Find and replace',
	'Show paragraph marks',
]);

/** Every control of the tabs that edit the document. */
const EDITING_CONTROLS = ['Home', 'Insert', 'Layout', 'References', 'Mailings', 'Table']
	.map((panel) => `.ribbon-panel[data-panel="${panel}"] :is(button,select,input)`)
	.join();

const NOT_SORT = ':not([data-localearialabel="Sort"],[aria-label="Sort"])';
/** The controls that apply direct formatting (the Font and Paragraph groups), but not Sort. */
const FORMATTING_CONTROLS = [
	'.ribbon-panel[data-panel="Home"] .ribbon-group:is([data-label="Font"],[data-label="Paragraph"])',
	'.ribbon-panel[data-panel="Layout"] .ribbon-group[data-label="Paragraph"]',
]
	.map((group) => `${group} :is(button,select,input)${NOT_SORT}`)
	.join();

/** What an enforced protection greys out. */
export interface RestrictedControls {
	/** The editing and formatting controls in the toolbar. */
	controls: HTMLElement[];
	/** The Review commands, by their English label. */
	review: readonly string[];
}

export function restrictedControls(
	toolbar: HTMLElement,
	protection: DocumentProtection | undefined,
): RestrictedControls {
	const restriction = editRestrictionOf(protection);
	const selectors: string[] = [];
	// Formatting protection greys out direct formatting only; styles stay (locked ones are not offered).
	if (formattingRestricted(protection)) selectors.push(FORMATTING_CONTROLS);
	if (restriction && restriction !== 'trackedChanges') selectors.push(EDITING_CONTROLS);
	return {
		controls: selectors.length
			? [...toolbar.querySelectorAll<HTMLElement>(selectors.join())].filter(
					(control) =>
						!STAYS_ON.has(
							control.dataset.localearialabel ?? control.getAttribute('aria-label') ?? '',
						),
				)
			: [],
		// Tracked changes protection owns Track Changes and the accept/reject commands, and a read
		// only document takes no comments.
		review: restriction
			? [
					...['Track changes', 'Accept', 'Reject', 'Accept all', 'Reject all'],
					...(restriction === 'readOnly' ? ['Add comment', 'Delete comment'] : []),
				]
			: [],
	};
}
