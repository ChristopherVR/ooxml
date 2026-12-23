import type { VisioDocument, VisioPage, VisioShape } from './model';
import { documentSetting } from './snap-glue';

/** What Visio's Protect Document dialog covers: the drawing's DocumentSettings. */
export interface VisioDocumentProtection {
	/** The styles cannot be changed. */
	styles?: boolean;
	/** Shapes locked against selection (LockSelect) cannot be selected. */
	shapes?: boolean;
	/** Background pages cannot be changed or deleted. */
	backgrounds?: boolean;
	/** The masters of the drawing cannot be changed. */
	masters?: boolean;
}

/** The DocumentSettings child of each part, as Visio 16 saves it. */
export const VISIO_PROTECTION_SETTINGS = {
	styles: 'ProtectStyles',
	shapes: 'ProtectShapes',
	backgrounds: 'ProtectBkgnds',
	masters: 'ProtectMasters',
} as const satisfies Record<keyof VisioDocumentProtection, string>;
export const VISIO_PROTECTION_PARTS = Object.keys(
	VISIO_PROTECTION_SETTINGS,
) as (keyof VisioDocumentProtection)[];

/** The protected parts of a VisioDocument root; `undefined` when nothing is protected. */
export function readVisioDocumentProtection(
	settings: Element | undefined,
): VisioDocumentProtection | undefined {
	const set = VISIO_PROTECTION_PARTS.filter((part) =>
		documentSetting(settings, VISIO_PROTECTION_SETTINGS[part]),
	);
	return set.length ? Object.fromEntries(set.map((part) => [part, true])) : undefined;
}

export const PROTECTED_MASTERS = 'Protect Document protects the masters of this drawing.';
export const PROTECTED_BACKGROUNDS =
	'Protect Document protects the background pages of this drawing.';
/** Protect Document covers shapes and the shape is locked against selection. */
export const visioSelectionLocked = (
	document: Pick<VisioDocument, 'protection'> | null | undefined,
	shape: Pick<VisioShape, 'locks'>,
): boolean => !!document?.protection?.shapes && !!shape.locks?.select;

/**
 * Why Protect Document refuses these edits, if it does. As in Visio this guards the editor's own
 * commands; a program that edits the file itself is not stopped.
 */
export function visioProtectionRefusal(
	document: Pick<VisioDocument, 'protection'> & {
		pages: readonly Pick<VisioPage, 'id' | 'isBackground' | 'backgroundPageId'>[];
	},
	edits: readonly { type: string; pageId?: string }[],
): string | undefined {
	const { protection } = document;
	if (protection?.masters && edits.some((edit) => edit.type === 'edit-document-master'))
		return PROTECTED_MASTERS;
	if (!protection?.backgrounds) return undefined;
	const pages = new Map(document.pages.map((page) => [page.id, page]));
	const touches = edits.some((edit) => {
		const page = edit.pageId === undefined ? undefined : pages.get(edit.pageId);
		if (page?.isBackground) return true;
		// Design > Backgrounds and Borders draw on the background page behind this one.
		const behind = edit.type === 'set-page-decoration' ? page?.backgroundPageId : undefined;
		return behind !== undefined && !!pages.get(behind)?.isBackground;
	});
	return touches ? PROTECTED_BACKGROUNDS : undefined;
}
