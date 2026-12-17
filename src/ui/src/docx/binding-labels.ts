import { formatKeys, isMacPlatform } from './keyboard';
import type { LocalizationKey } from './localization';

export const INSERT_LINK_BINDING = 'Mod-k';
export const INSERT_COLUMN_BREAK_BINDING = 'Mod-Shift-Enter';

export function insertLinkShortcutKeys(mac: boolean): string {
	return formatKeys(INSERT_LINK_BINDING.replaceAll('-', '+'), mac);
}

/**
 * Labels for the editor's ProseMirror key bindings. The help dialog lists exactly the bindings that
 * have a label here, and ribbon tooltips append the same keys ("Bold (Ctrl+B)"), so a shortcut is
 * documented in one place. A label that is also a ribbon control's English name links the two.
 */
/** The field keys (`field-commands.ts`), listed in the help dialog after the editor's bindings. */
export const FIELD_BINDING_LABELS: Record<string, LocalizationKey> = {
	F9: 'menu.updateField',
	'Shift-F9': 'menu.toggleFieldCodes',
	'Alt-F9': 'shortcut.toggleAllFieldCodes',
	'Mod-F11': 'shortcut.lockFields',
	'Mod-Shift-F11': 'shortcut.unlockFields',
	'Mod-Shift-F9': 'shortcut.unlinkFields',
};

export const EDITOR_BINDING_LABELS: Record<string, LocalizationKey> = {
	'Mod-z': 'Undo',
	'Mod-y': 'Redo',
	'Mod-Shift-z': 'Redo',
	'Mod-b': 'Bold',
	'Mod-i': 'Italic',
	'Mod-u': 'Underline',
	'Mod-Shift-k': 'Small caps',
	'Mod-l': 'Align left',
	'Mod-e': 'Align center',
	'Mod-r': 'Align right',
	'Mod-j': 'Justify',
	'Mod-Shift-.': 'Grow font',
	'Mod-Shift-,': 'Shrink font',
	'Mod-=': 'Subscript',
	'Mod-Shift-=': 'Superscript',
	'Mod-Space': 'Clear formatting',
	'Shift-Enter': 'shortcut.lineBreak',
	Tab: 'Increase list level',
	'Shift-Tab': 'Decrease list level',
	'Mod-Enter': 'Insert page break',
	[INSERT_COLUMN_BREAK_BINDING]: 'Insert column break',
};

/** Extra shortcuts that live outside the ProseMirror keymap, by ribbon control label. */
const EXTERNAL_HINTS: Record<string, string> = {
	'Find and replace': 'Mod+F',
	Replace: 'Mod+H',
	Print: 'Mod+P',
	'Select all': 'Mod+A',
	Copy: 'Mod+C',
	Cut: 'Mod+X',
	Paste: 'Mod+V',
};

/** The shortcut for a ribbon control's English label, formatted for the platform, if it has one. */
export function shortcutHint(label: string, mac = isMacPlatform()): string | undefined {
	if (label === 'Insert link') return insertLinkShortcutKeys(mac);
	const external = EXTERNAL_HINTS[label];
	if (external) return formatKeys(external, mac);
	const binding = Object.entries(EDITOR_BINDING_LABELS).find(([, name]) => name === label)?.[0];
	return binding ? formatKeys(binding.replaceAll('-', '+'), mac) : undefined;
}
