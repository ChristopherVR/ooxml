/**
 * `<docx-editor>`'s `customization` property: the shared contract of `ooxml-core/embedding`
 * (capabilities, hidden ribbon tabs, host File tab pages, host context-menu commands) bound to
 * Word. The host passes
 * one plain object; `resolveWordCustomization` turns it into the sets every render site asks,
 * so the ribbon, the File tab, the context menu, the shortcuts and the file commands agree.
 */
import type { EditingUser } from 'ooxml-core/docx/ui';
import {
	FILE_RIBBON_TAB,
	capabilityHiddenActions,
	hiddenRibbonTabs,
	isCapabilityEnabled,
	type CapabilityActionMap,
	type EditorCustomization,
	type HostBackstagePage,
	type HostMenuCommand,
	type HostRegionContextBase,
	type HostRegionRenderer,
	type PeopleDirectoryProvider,
	type ProofingProviders,
} from 'ooxml-core/embedding';
import {
	WORD_CAPABILITY_ACTIONS,
	WORD_CAPABILITY_BACKSTAGE_PAGES,
	WORD_CAPABILITY_FILE_COMMANDS,
	WORD_CAPABILITY_MENU_ITEMS,
	WORD_CAPABILITY_SHORTCUTS,
	type RibbonActionId,
	type WordBackstagePageId,
	type WordCapabilityId,
	type WordFileCommandId,
	type WordRibbonTabId,
	type WordShortcutId,
} from 'ooxml-core/docx/ui';
import {
	resolveRevisionPolicy,
	type ResolvedWordRevisionPolicy,
	type WordRevisionPolicy,
} from './revision-policy';

/** What a host region (a File tab page) of `<docx-editor>` receives. */
export interface WordRegionContext extends HostRegionContextBase {
	/** The `<docx-editor>` element: its whole public API (save, documentModel, readOnly...). */
	readonly editor: HTMLElement;
	/** The document's file name. */
	readonly fileName: string;
}

/** What a host context-menu command of `<docx-editor>` receives: the menu's selection. */
export interface WordMenuContext {
	/** The selected text; empty for a caret. */
	readonly selectedText: string;
	/** Selection start and end, as document positions (equal for a caret). */
	readonly from: number;
	readonly to: number;
	/** True when the document cannot be edited (prop, capability, protection, collaboration). */
	readonly readOnly: boolean;
	readonly inTable: boolean;
	readonly onLink: boolean;
}

export type WordRegionRenderer = HostRegionRenderer<HTMLElement, WordRegionContext>;
export type WordBackstagePage = HostBackstagePage<WordRegionRenderer>;
export type WordMenuCommand = HostMenuCommand<WordMenuContext>;

/**
 * Who may act on a comment: everyone (`any`, the default), only the comment's author (`own`,
 * matched against `reviewAuthor`) or nobody (`none`).
 */
export type WordCommentRule = 'any' | 'own' | 'none';

/**
 * `customization.comments`: who may resolve or reopen a thread (its first comment's author for
 * `own`) and who may delete a comment. A review workflow policy, not document protection: the
 * comment capability and `w:documentProtection` still decide whether comments can change at all.
 */
export interface WordCommentPolicy {
	readonly resolve?: WordCommentRule | undefined;
	readonly delete?: WordCommentRule | undefined;
}

/** `customization.forceTrackChanges` in its object form (the same as `true`, with options). */
export interface WordForcedTracking {
	/**
	 * Saves the Track Changes and formatting tracking settings the document was opened with rather
	 * than the forced ones: the recorded changes are kept, and Word opens the file as it was set.
	 */
	readonly restoreOnSave?: boolean | undefined;
}

/** The whole `customization` object of `<docx-editor>`. Every field is optional. */
export type WordCustomization = EditorCustomization<
	WordCapabilityId,
	WordRegionRenderer,
	WordMenuContext,
	WordRibbonTabId | 'table'
> & {
	/**
	 * The font names the Font box and the Font dialog offer instead of Word's list: the fonts the
	 * readers have, the house fonts among them. Unset or empty: Word's list.
	 */
	readonly fontFamilies?: readonly string[] | null | undefined;
	/** Who may resolve, reopen and delete comments (a review policy, not protection). */
	readonly comments?: WordCommentPolicy | null | undefined;
	/**
	 * Word's on-screen cues for headers and footers in Print Layout: they are drawn faded while the
	 * body is edited and at full strength while one is open; an open header or footer is marked by
	 * a dashed line across each page and a tab naming the story. Printing and PDF export are
	 * unchanged.
	 */
	readonly headerFooterCues?: boolean | undefined;
	/** Who may accept and who may reject tracked changes (`any`, `own` or `none` each). */
	readonly revisions?: WordRevisionPolicy | null | undefined;
	/**
	 * Keeps Track Changes on, as Word's tracked-changes protection does, while changes can still be
	 * accepted and rejected: the document opens with Track Changes and formatting tracking on,
	 * nothing turns them off, and commands whose effect is not tracked (Design, style authoring)
	 * are unavailable. Nothing is written to `w:documentProtection`; `{ restoreOnSave: true }` also
	 * saves the tracking settings the document was opened with.
	 */
	readonly forceTrackChanges?: boolean | WordForcedTracking | undefined;
	/**
	 * Who is editing, as the host has established it: the names (`w:ed`, an account or e-mail) and
	 * groups (`w:edGrp`, such as `editors`) whose Restrict Editing exceptions this person may edit.
	 * Unset, only the exceptions for everyone open: `reviewAuthor` is a name anyone can type.
	 */
	readonly protectionUser?: EditingUser | null | undefined;
	/**
	 * `true` lets the browser load pictures a document links to on the web (`http:` or `https:`),
	 * which tells those servers that the document was opened. Off by default: the frame then says
	 * that the picture was not downloaded. The PDF export never requests them.
	 */
	readonly allowExternalContent?: boolean | undefined;
	/**
	 * `false` keeps the notes, comments, bookmarks, styles, lists, shapes, charts and pictures of
	 * copied text in the page: another browser tab or window, or this page once it is loaded again,
	 * then gets the text alone. On by default: Copy puts them on the clipboard with the text, where
	 * other programs can read them.
	 */
	readonly copyBetweenWindows?: boolean | undefined;
};

/** Whether `rule` lets `currentAuthor` act on a comment written by `commentAuthor`. */
export function commentRuleAllows(
	rule: WordCommentRule,
	commentAuthor: string | undefined,
	currentAuthor: string,
): boolean {
	return (
		rule === 'any' ||
		(rule === 'own' && commentAuthor !== undefined && commentAuthor === currentAuthor)
	);
}

/** A customisation resolved into what each render site asks. */
export interface ResolvedWordCustomization {
	/** False when `capabilities.edit` is off: the document opens read-only. */
	readonly canEdit: boolean;
	/** Ribbon controls the capabilities remove, unioned with `hiddenActions` by the ribbon. */
	readonly hiddenActions: readonly RibbonActionId[];
	readonly fileCommands: ReadonlySet<WordFileCommandId>;
	readonly backstagePages: ReadonlySet<WordBackstagePageId>;
	readonly shortcuts: ReadonlySet<WordShortcutId>;
	/** Built-in context-menu entries to remove. */
	readonly menuItems: ReadonlySet<string>;
	/** True when `copy` is off: the editor also refuses copy and cut from the keyboard. */
	readonly blockCopy: boolean;
	readonly extraPages: readonly WordBackstagePage[];
	readonly menuCommands: readonly WordMenuCommand[];
	/** The native tabs the host removed (`ribbon.hiddenTabs`), `file` included. */
	readonly hiddenTabs: ReadonlySet<string>;
	/** True when `file` is hidden: the File tab and its backstage are gone. */
	readonly fileHidden: boolean;
	/** The host's font names (trimmed, blanks left out), or undefined for Word's list. */
	readonly fontFamilies: readonly string[] | undefined;
	/** `customization.comments` with its defaults (`any`). */
	readonly comments: Required<{ [K in keyof WordCommentPolicy]: WordCommentRule }>;
	/** `customization.headerFooterCues`. */
	readonly headerFooterCues: boolean;
	/** `customization.revisions` with its defaults (`any`). */
	readonly revisions: ResolvedWordRevisionPolicy;
	/** `customization.forceTrackChanges` (`true` or an object). */
	readonly forceTrackChanges: boolean;
	/** `customization.protectionUser`. */
	readonly protectionUser: EditingUser | undefined;
	/** `customization.allowExternalContent`. */
	readonly allowExternalContent: boolean;
	/** `customization.copyBetweenWindows`. */
	readonly copyBetweenWindows: boolean;
	/** `customization.forceTrackChanges.restoreOnSave`. */
	readonly restoreTrackingOnSave: boolean;
	/** The host's people directory for @mentions in comments; without one `@` is plain text. */
	readonly people: PeopleDirectoryProvider | undefined;
	/** The host's spelling, thesaurus and translation services (`customization.proofing`). */
	readonly proofing: ProofingProviders;
}

/** Resolves a host customisation (none: everything on, nothing added). */
export function resolveWordCustomization(
	customization?: WordCustomization | null,
): ResolvedWordCustomization {
	const capabilities = customization?.capabilities;
	const set = <T extends string>(map: CapabilityActionMap<WordCapabilityId, T>) =>
		new Set(capabilityHiddenActions(capabilities, map));
	const configuredTabs = hiddenRibbonTabs(customization?.ribbon);
	const forced = customization?.forceTrackChanges;
	const hiddenTabs: ReadonlySet<string> = configuredTabs.has('table')
		? new Set([...configuredTabs, 'table-design', 'table-layout'])
		: configuredTabs;
	return {
		canEdit: isCapabilityEnabled(capabilities, 'edit'),
		hiddenActions: capabilityHiddenActions(capabilities, WORD_CAPABILITY_ACTIONS),
		fileCommands: set(WORD_CAPABILITY_FILE_COMMANDS),
		backstagePages: set(WORD_CAPABILITY_BACKSTAGE_PAGES),
		shortcuts: set(WORD_CAPABILITY_SHORTCUTS),
		menuItems: set(WORD_CAPABILITY_MENU_ITEMS),
		blockCopy: !isCapabilityEnabled(capabilities, 'copy'),
		extraPages: customization?.backstage?.extraPages ?? [],
		menuCommands: customization?.contextMenu?.extraCommands ?? [],
		hiddenTabs,
		fileHidden: hiddenTabs.has(FILE_RIBBON_TAB),
		fontFamilies: hostFontFamilies(customization?.fontFamilies),
		comments: {
			resolve: customization?.comments?.resolve ?? 'any',
			delete: customization?.comments?.delete ?? 'any',
		},
		headerFooterCues: customization?.headerFooterCues === true,
		revisions: resolveRevisionPolicy(customization?.revisions),
		forceTrackChanges: forced === true || (typeof forced === 'object' && forced !== null),
		protectionUser: customization?.protectionUser ?? undefined,
		allowExternalContent: customization?.allowExternalContent === true,
		copyBetweenWindows: customization?.copyBetweenWindows !== false,
		restoreTrackingOnSave: typeof forced === 'object' && forced?.restoreOnSave === true,
		people: customization?.people,
		proofing: customization?.proofing ?? {},
	};
}

function hostFontFamilies(value: readonly string[] | null | undefined) {
	const families = (value ?? []).map((family) => family.trim()).filter(Boolean);
	return families.length ? families : undefined;
}

/** The resolution of "no customisation", shared so it is allocated once. */
export const EMPTY_WORD_CUSTOMIZATION: ResolvedWordCustomization = resolveWordCustomization();
