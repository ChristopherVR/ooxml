import {
	readVisioDocumentProtection,
	VISIO_PROTECTION_PARTS,
	VISIO_PROTECTION_SETTINGS,
	type VisioDocumentProtection,
} from './document-protection';
import { documentSettings, writeDocumentSetting } from './edit-snap-glue';
import { fail } from './package-common';

/** Protect Document: the parts to protect or release; those left out stay as they are. */
export interface VisioDocumentProtectionEdit extends VisioDocumentProtection {
	type: 'set-document-protection';
}

/** Copy and validate a Protect Document command. */
export function snapshotDocumentProtectionEdit(
	edit: VisioDocumentProtectionEdit,
): VisioDocumentProtectionEdit {
	const result: VisioDocumentProtectionEdit = { type: 'set-document-protection' };
	for (const part of VISIO_PROTECTION_PARTS) {
		const value = edit[part];
		if (value === undefined) continue;
		if (typeof value !== 'boolean') fail('INVALID_EDIT', 'Document protection must be boolean.');
		result[part] = value;
	}
	if (Object.keys(result).length === 1)
		fail('INVALID_EDIT', 'Document protection changes nothing.');
	return result;
}

/** Write the changed parts into the VisioDocument root. Returns whether anything changed. */
export function setVisioDocumentProtection(
	document: Element,
	command: VisioDocumentProtectionEdit,
): boolean {
	const settings = documentSettings(document);
	const current = readVisioDocumentProtection(settings);
	let changed = false;
	for (const part of VISIO_PROTECTION_PARTS) {
		const value = command[part];
		if (value === undefined || value === !!current?.[part]) continue;
		writeDocumentSetting(settings, VISIO_PROTECTION_SETTINGS[part], value ? 1 : 0);
		changed = true;
	}
	return changed;
}
