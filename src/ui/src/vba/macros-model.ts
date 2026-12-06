/**
 * The Macros dialog's decisions as pure functions: which macros the typed name shows, which one it
 * names, and whether each command is available (with the reason when it is not).
 *
 * @module vba/macros-model
 */
import type { VbaTranslate } from './strings/index';
import type { VbaMacroEntry, VbaMacrosModel } from './types';

/** A macro name VBA accepts: a letter, then letters, digits and underscores, at most 255. */
export function isVbaMacroName(name: string): boolean {
	return name.length <= 255 && /^\p{L}[\p{L}\p{N}_]*$/u.test(name);
}

/** A module name VBA accepts: like a macro name, at most 31 characters. */
export function isVbaModuleName(name: string): boolean {
	return name.length <= 31 && /^\p{L}[\p{L}\p{N}_]*$/u.test(name);
}

/** A shortcut key Excel's Macro Options accepts: empty, or one letter. */
export function isVbaShortcut(key: string): boolean {
	return key === '' || /^\p{L}$/u.test(key);
}

const fold = (text: string) => text.toLocaleLowerCase();

/** The macros whose name (or qualified name) starts with `typed`, case-insensitively; all when empty. */
export function filterMacros(
	macros: readonly VbaMacroEntry[],
	typed: string,
): readonly VbaMacroEntry[] {
	const query = fold(typed.trim());
	if (!query) return macros;
	return macros.filter(
		(macro) => fold(macro.name).startsWith(query) || fold(macro.qualifiedName).startsWith(query),
	);
}

/** The macro `typed` names exactly (case-insensitive), or null. */
export function matchMacro(macros: readonly VbaMacroEntry[], typed: string): VbaMacroEntry | null {
	const query = fold(typed.trim());
	if (!query) return null;
	return (
		macros.find((macro) => fold(macro.name) === query || fold(macro.qualifiedName) === query) ??
		null
	);
}

/** A command's state: `enabled`, or disabled with an optional reason to show and announce. */
export interface VbaCommandState {
	enabled: boolean;
	reason?: string;
}

export interface VbaMacrosCommands {
	run: VbaCommandState;
	stepInto: VbaCommandState;
	edit: VbaCommandState;
	create: VbaCommandState;
	delete: VbaCommandState;
	options: VbaCommandState;
}

const on: VbaCommandState = { enabled: true };
const off = (reason?: string): VbaCommandState =>
	reason ? { enabled: false, reason } : { enabled: false };

/** Each command's state for the typed name. */
export function macrosCommands(
	model: VbaMacrosModel,
	typed: string,
	t: VbaTranslate,
): VbaMacrosCommands {
	const match = matchMacro(model.macros, typed);
	const name = typed.trim();
	const runReason = model.disabledReason ?? t('macrosDisabled');
	const editReason = model.editDisabledReason ?? model.disabledReason ?? t('macrosDisabled');
	const editable = (needsMatch: boolean): VbaCommandState => {
		if (!model.canEdit) return off(editReason);
		return needsMatch && !match ? off() : on;
	};
	let create: VbaCommandState;
	if (!model.canEdit) create = off(editReason);
	else if (!name || match) create = off(match ? t('createNeedsNewName') : undefined);
	else if (!isVbaMacroName(name)) create = off(t('invalidMacroName'));
	else create = on;
	return {
		run: !model.canRun ? off(runReason) : match ? on : off(),
		stepInto: off(t('stepIntoUnavailable')),
		edit: editable(true),
		create,
		delete: editable(true),
		options: editable(true),
	};
}
