/**
 * The quick-access row's "More options" (...) menu: which of its entries a
 * binding may offer, decided once for all five.
 *
 * Each binding keeps its own table (icons, handlers, labels) and asks
 * {@link isOverflowMenuEntryAvailable} per entry, so a host's customisation
 * and a read-only deck remove the same entries everywhere:
 *
 *  - an entry whose dialog the host hid (`hiddenDialogs`, or a capability that
 *    hides it) is absent;
 *  - on a read-only deck the commands that change the file (Protect
 *    Presentation, Embed Fonts, and Version History, whose Restore replaces the
 *    open deck) are absent; Document Properties stays, since its dialog opens
 *    read-only there;
 *  - `capabilities.copy: false` removes Copy Slide as Image.
 *
 * @module render/overflow-menu
 */
import {
	isCopyAllowed,
	isDialogAvailable,
	isEditingAllowed,
	isPanelVisible,
} from './customization/customization-resolve';
import type { ResolvedCustomization } from './customization/customization-resolve';
import { isActionHidden } from './toolbar-actions';
import type { ToolbarActionId } from './toolbar-actions';

/** Every entry the overflow menu can offer. */
export type OverflowMenuEntryId =
	| 'png'
	| 'pdf'
	| 'video'
	| 'gif'
	| 'saveAsPptx'
	| 'saveAsPpsx'
	| 'saveAsPptm'
	| 'saveAsPpt'
	| 'print'
	| 'copyImage'
	| 'accessibilityCheck'
	| 'keyboardShortcuts'
	| 'versionHistory'
	| 'documentProperties'
	| 'passwordProtection'
	| 'fontEmbedding'
	| 'digitalSignatures';

/** The canonical order of the entries (React's `OV` table). */
export const OVERFLOW_MENU_ENTRY_IDS: readonly OverflowMenuEntryId[] = [
	'png',
	'pdf',
	'video',
	'gif',
	'saveAsPptx',
	'saveAsPpsx',
	'saveAsPptm',
	'saveAsPpt',
	'print',
	'copyImage',
	'accessibilityCheck',
	'keyboardShortcuts',
	'versionHistory',
	'documentProperties',
	'passwordProtection',
	'fontEmbedding',
	'digitalSignatures',
];

/** What the binding knows that the customisation does not. */
export interface OverflowMenuGate {
	/**
	 * The binding's own edit state (its read-only prop, Protected View, ...).
	 * It is combined with the host's `capabilities.edit`.
	 */
	canEdit: boolean;
	/** The legacy `hiddenActions` list; `export` there removes the export and Save As rows. */
	hiddenActions?: readonly ToolbarActionId[] | undefined;
	/** Whether the open deck has macros; `false` removes Save as .pptm, `undefined` keeps it. */
	hasMacros?: boolean | undefined;
}

const EXPORT_ENTRIES: ReadonlySet<OverflowMenuEntryId> = new Set(['png', 'pdf', 'video', 'gif']);
const SAVE_AS_ENTRIES: ReadonlySet<OverflowMenuEntryId> = new Set([
	'saveAsPptx',
	'saveAsPpsx',
	'saveAsPptm',
	'saveAsPpt',
]);

function exportHidden(resolved: ResolvedCustomization, gate: OverflowMenuGate): boolean {
	return resolved.hiddenActions.has('export') || isActionHidden('export', gate.hiddenActions);
}

/** The overflow rows that are also File tab cards share the card's host switch. */
function cardHidden(resolved: ResolvedCustomization, id: OverflowMenuEntryId): boolean {
	return (resolved.hiddenBackstageCards as ReadonlySet<string>).has(id);
}

/** True when the overflow menu offers `id` for this customisation and deck. */
export function isOverflowMenuEntryAvailable(
	resolved: ResolvedCustomization,
	id: OverflowMenuEntryId,
	gate: OverflowMenuGate,
): boolean {
	const canEdit = gate.canEdit && isEditingAllowed(resolved);
	if (EXPORT_ENTRIES.has(id)) {
		return !exportHidden(resolved, gate) && !cardHidden(resolved, id);
	}
	if (SAVE_AS_ENTRIES.has(id)) {
		return (
			!exportHidden(resolved, gate) &&
			!resolved.hiddenBackstagePages.has('saveAs') &&
			!cardHidden(resolved, id) &&
			(id !== 'saveAsPptm' || gate.hasMacros !== false)
		);
	}
	switch (id) {
		case 'print':
			return isDialogAvailable(resolved, 'print');
		case 'copyImage':
			return isCopyAllowed(resolved) && !resolved.hiddenBackstageCards.has('copyImage');
		case 'accessibilityCheck':
			return isPanelVisible(resolved, 'accessibilityPane');
		case 'keyboardShortcuts':
			return isDialogAvailable(resolved, 'options');
		case 'versionHistory':
			return canEdit;
		case 'passwordProtection':
			return canEdit && isDialogAvailable(resolved, 'passwordProtection');
		case 'fontEmbedding':
			return canEdit;
		case 'digitalSignatures':
			return isDialogAvailable(resolved, 'signatures');
		default:
			return true;
	}
}

/** The entries the overflow menu leaves out, for `filterMenuEntries`-style lists. */
export function hiddenOverflowMenuEntries(
	resolved: ResolvedCustomization,
	gate: OverflowMenuGate,
): ReadonlySet<OverflowMenuEntryId> {
	return new Set(
		OVERFLOW_MENU_ENTRY_IDS.filter((id) => !isOverflowMenuEntryAvailable(resolved, id, gate)),
	);
}

/**
 * Drop the separator items a filtered menu no longer needs: leading, trailing
 * and doubled ones. For tables that keep separators as their own rows.
 */
export function compactMenuSeparators<T>(
	items: readonly T[],
	isSeparator: (item: T) => boolean,
): T[] {
	const result: T[] = [];
	for (const item of items) {
		if (isSeparator(item)) {
			const last = result.at(-1);
			if (last !== undefined && !isSeparator(last)) {
				result.push(item);
			}
			continue;
		}
		result.push(item);
	}
	const last = result.at(-1);
	if (last !== undefined && isSeparator(last)) {
		result.pop();
	}
	return result;
}
