/** The notices about slides of another deck: what stayed behind, and what only this copy has. */
import type { FontLeftOut, FontLeftOutReason } from 'ooxml-core/pptx';

import type { CompatibilityWarningToast } from './compatibility-warning-toasts';

const FONT_KEYS: Readonly<Record<FontLeftOutReason, string>> = {
	fontLicence: 'pptx.slideImport.fontLicence',
	fontSize: 'pptx.slideImport.fontSize',
	fontKept: 'pptx.slideImport.fontKept',
	fontMissing: 'pptx.slideImport.fontMissing',
};
/** The names come from the file: a notice shows a few of them, not a page. */
const MAX_NAMES = 8;
const MAX_NAME_LENGTH = 40;

const namesOf = (fonts: ReadonlySet<string>): string => {
	const names = [...fonts]
		.slice(0, MAX_NAMES)
		.map((name) => (name.length > MAX_NAME_LENGTH ? `${name.slice(0, MAX_NAME_LENGTH)}…` : name));
	return names.join(', ') + (fonts.size > MAX_NAMES ? ', …' : '');
};

/** The notice about embedded fonts that did not come with the slides; `undefined` when all did. */
export function fontsLeftOutToast(
	leftOut: readonly FontLeftOut[],
): CompatibilityWarningToast | undefined {
	const byReason = new Map<FontLeftOutReason, Set<string>>();
	for (const { reason, font } of leftOut) {
		byReason.set(reason, (byReason.get(reason) ?? new Set<string>()).add(font));
	}
	if (byReason.size === 0) return undefined;
	return {
		id: 'slide-import-fonts',
		code: 'SLIDE_IMPORT_FONTS_LEFT_OUT',
		severity: 'warning',
		messageKey: 'pptx.slideImport.fontsLeftOut',
		details: [...byReason].map(([reason, fonts]) => ({
			key: FONT_KEYS[reason],
			params: { fonts: namesOf(fonts) },
		})),
	};
}

/** A room shares its slides; the table styles and fonts of a deck stay with whoever added them. */
export const IMPORT_NOT_SHARED_TOAST: CompatibilityWarningToast = {
	id: 'slide-import-not-shared',
	code: 'SLIDE_IMPORT_NOT_SHARED',
	severity: 'warning',
	messageKey: 'pptx.slideImport.notShared',
};
