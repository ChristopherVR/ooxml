// While a restriction is enforced Word greys out the commands it forbids. This does the same to
// the ribbon: editing tabs are disabled (the viewing commands stay), and Track Changes and
// Accept/Reject are disabled when tracked changes protection owns them.
import { styleLocks, type DocumentModel, type DocumentProtection } from 'ooxml-core/docx';
import { editRestrictionPlugin, restrictedControls, type EditingUser } from 'ooxml-core/docx/ui';
import { findLocalizedControl, translate, type EditorLocale } from './localization';

const REASON = 'Editing is restricted by document protection';

const TITLE = 'data-protection-title';

/** Holds a text editor (the body, a header, a note) to the document's protection. */
export const protectionPlugin = (host: {
	model(): DocumentModel;
	locale(): EditorLocale;
	/** Who the host says is editing (`customization.protectionUser`). */
	protectionUser?(): EditingUser | undefined;
}) =>
	editRestrictionPlugin(
		() => host.model().protection,
		() => host.protectionUser?.(),
		() => styleLocks(host.model()),
		(view) =>
			void import('./protection-notice').then((notice) =>
				notice.showProtectionNotice(view, translate(host.locale(), REASON)),
			),
	);

/** Disables the commands the enforced protection forbids, and enables nothing it did not disable. */
export function syncProtectionControls(
	toolbar: HTMLElement,
	protection: DocumentProtection | undefined,
	locale: EditorLocale,
): void {
	// Put back the tooltips of controls an earlier protection disabled.
	for (const control of toolbar.querySelectorAll<HTMLElement>(`[${TITLE}]`)) {
		control.title = control.getAttribute(TITLE) ?? '';
		control.removeAttribute(TITLE);
	}
	const { controls, review } = restrictedControls(toolbar, protection);
	if (!controls.length && !review.length) {
		// A document without restrictions took the place of one whose refusal still shows.
		const root = toolbar.getRootNode() as Document | ShadowRoot;
		root.querySelector('.dve-protection-notice')?.remove();
	}
	const commands = review.map((label) => findLocalizedControl<HTMLButtonElement>(toolbar, label));
	for (const control of [...controls, ...commands]) {
		if (!control) continue;
		(control as HTMLButtonElement).disabled = true;
		if (!control.hasAttribute(TITLE)) control.setAttribute(TITLE, control.title);
		control.title = translate(locale, REASON);
	}
}
