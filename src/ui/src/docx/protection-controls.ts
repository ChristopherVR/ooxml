// While a restriction is enforced Word greys out the commands it forbids. This does the same to
// the ribbon: editing tabs are disabled (the viewing commands stay), and Track Changes and
// Accept/Reject are disabled when tracked changes protection owns them.
import type { DocumentProtection } from 'ooxml-core/docx';
import {
	EDITING_CONTROLS,
	editRestrictionOf,
	FORMATTING_CONTROLS,
	formattingRestricted,
	reviewLabelsLocked,
	STAYS_ON,
} from 'ooxml-core/docx/ui';
import { findLocalizedControl, translate, type EditorLocale } from './localization';

const REASON = 'Editing is restricted by document protection';

const TITLE = 'data-protection-title';

/** Disables the commands the enforced protection forbids, and enables nothing it did not disable. */
export function syncProtectionControls(
	toolbar: HTMLElement,
	protection: DocumentProtection | undefined,
	locale: EditorLocale,
): void {
	const restriction = editRestrictionOf(protection);
	const lock = (control: HTMLElement) => {
		(control as HTMLButtonElement).disabled = true;
		if (!control.hasAttribute(TITLE)) control.setAttribute(TITLE, control.title);
		control.title = translate(locale, REASON);
	};
	const lockAll = (selector: string) => {
		for (const control of toolbar.querySelectorAll<HTMLElement>(selector))
			if (
				!STAYS_ON.has(control.dataset.localearialabel ?? control.getAttribute('aria-label') ?? '')
			)
				lock(control);
	};
	// Put back the tooltips of controls an earlier protection disabled.
	for (const control of toolbar.querySelectorAll<HTMLElement>(`[${TITLE}]`)) {
		control.title = control.getAttribute(TITLE) ?? '';
		control.removeAttribute(TITLE);
	}
	// Formatting protection greys out direct formatting only; styles stay (locked ones are not offered).
	if (formattingRestricted(protection)) lockAll(FORMATTING_CONTROLS);
	if (!restriction) return;
	if (restriction !== 'trackedChanges') lockAll(EDITING_CONTROLS);
	// Tracked changes protection owns Track Changes and the accept/reject commands.
	for (const label of reviewLabelsLocked(restriction)) {
		const control = findLocalizedControl<HTMLButtonElement>(toolbar, label);
		if (control) lock(control);
	}
}
