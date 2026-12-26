/**
 * Decision functions that apply a resolved customisation to the descriptor
 * lists the bindings already render: the File > Options schema, the File tab
 * navigation and cards, and the two right-click menus.
 *
 * Each takes the list a binding would have rendered anyway and returns the
 * list it should render instead, so wiring a binding is a one-line change at
 * the render site rather than a new branch per id.
 *
 * @module render/customization/customization-surfaces
 */
import type { HostBackstagePage } from './customization-regions';
import type { BackstagePage } from '../backstage';
import type { BackstageCard, BackstageCardId } from '../backstage-cards';
import type { CanvasContextMenuEntry } from '../canvas-context-menu-commands';
import type { ContextMenuEntry } from '../context-menu-commands';
import type {
	ViewerOptionsControl,
	ViewerOptionsSection,
	ViewerOptionsTabDefinition,
} from '../options/viewer-options-controls';
import { isActionHidden } from '../toolbar-actions';
import type { ToolbarActionId } from '../toolbar-actions';
import { EMPTY_RESOLVED_CUSTOMIZATION, isEditingAllowed } from './customization-resolve';
import { isRibbonControlVisible } from './ribbon-control-visibility';
import type { ResolvedCustomization } from './customization-resolve';
import type { OptionsPageId, OptionsSectionId, OptionsSettingId } from './customization-types';
import { withHostMenuCommands } from './host-menu-commands';
import { hostBackstageItemId, placeHostBackstagePages } from 'ooxml-core/embedding';
import type {
	HostElementMenuContext,
	HostCanvasMenuContext,
	CustomizedContextMenuEntry,
	CustomizedCanvasContextMenuEntry,
} from './host-menu-commands';

/** The Present menu and presenter console share the Slide Show tab's subtitles switch. */
export function isSubtitlesControlVisible(
	resolved: ResolvedCustomization = EMPTY_RESOLVED_CUSTOMIZATION,
): boolean {
	return isRibbonControlVisible(resolved, 'slideShow.captions.subtitles');
}

/**
 * Whether a slide show captions what is said. Subtitles on the Slide Show tab, in the Present menu
 * and in Set Up Slide Show, Captions in Presenter View and the `J` key all switch `showSubtitles`.
 * Each binding asks here before it listens, so the host's switch wins over all of them.
 */
export function areCaptionsOn(
	properties: { showSubtitles?: boolean | undefined },
	resolved: ResolvedCustomization = EMPTY_RESOLVED_CUSTOMIZATION,
): boolean {
	return resolved.captionsAllowed && properties.showSubtitles === true;
}

/** The properties after one of those commands or `J`: unchanged where the host allows no captions. */
export function toggleCaptions<T extends { showSubtitles?: boolean | undefined }>(
	properties: T,
	resolved: ResolvedCustomization = EMPTY_RESOLVED_CUSTOMIZATION,
): T {
	return resolved.captionsAllowed
		? { ...properties, showSubtitles: properties.showSubtitles !== true }
		: properties;
}

/**
 * Properties that something else than those commands brings, such as an undo step or a version that
 * others stored, with captions as they are set now: only the presenter turns the microphone on.
 */
export function keepCaptions<T extends { showSubtitles?: boolean | undefined }>(
	next: T,
	current: { showSubtitles?: boolean | undefined },
): T {
	const isOn = current.showSubtitles === true;
	return (next.showSubtitles === true) === isOn ? next : { ...next, showSubtitles: isOn };
}

/** Visibility of the Slide Show commands repeated in the Present split button. */
export function presentMenuVisibility(
	resolved: ResolvedCustomization,
	hiddenActions?: readonly ToolbarActionId[],
) {
	return {
		presenterView: isRibbonControlVisible(resolved, 'slideShow.present.presenterView'),
		rehearseTimings: isRibbonControlVisible(resolved, 'slideShow.setUp.rehearseTimings'),
		setUpSlideShow: isRibbonControlVisible(resolved, 'slideShow.setUp.setUpSlideShow'),
		broadcast:
			isRibbonControlVisible(resolved, 'slideShow.present.broadcast') &&
			!resolved.hiddenActions.has('broadcast') &&
			!isActionHidden('broadcast', hiddenActions),
		subtitles: isSubtitlesControlVisible(resolved),
	};
}

/** The `<group>.<key>` id of a schema control. */
export function optionsSettingIdOf(control: ViewerOptionsControl): OptionsSettingId {
	return `${control.group}.${control.key}` as OptionsSettingId;
}

/** True unless the host hid this Options page. */
export function isOptionsPageVisible(
	resolved: ResolvedCustomization,
	page: OptionsPageId,
): boolean {
	return !resolved.hiddenOptionsPages.has(page);
}

/** True when the host locked this setting to a fixed value. */
export function isSettingLocked(resolved: ResolvedCustomization, id: OptionsSettingId): boolean {
	return Object.hasOwn(resolved.lockedSettings, id);
}

/** True unless the host hid this setting. */
export function isSettingVisible(resolved: ResolvedCustomization, id: OptionsSettingId): boolean {
	return !resolved.hiddenSettings.has(id);
}

function customizeSection(
	tabId: string,
	section: ViewerOptionsSection,
	resolved: ResolvedCustomization,
): ViewerOptionsSection | null {
	if (resolved.hiddenOptionsSections.has(`${tabId}.${section.id}` as OptionsSectionId)) {
		return null;
	}
	const controls = section.controls
		.filter((control) => isSettingVisible(resolved, optionsSettingIdOf(control)))
		.map((control) =>
			isSettingLocked(resolved, optionsSettingIdOf(control))
				? { ...control, readOnly: true }
				: control,
		);
	// A section that lost every control and has no bespoke block is an empty
	// heading; drop it. One that was empty to begin with keeps its shape.
	if (controls.length === 0 && section.controls.length > 0 && !section.special) {
		return null;
	}
	return { ...section, controls };
}

/**
 * The File > Options tabs to render: hidden pages, sections and settings
 * removed, locked settings marked `readOnly`. A page that loses every section
 * (and has no bespoke pane) is removed too. Returns the input unchanged when
 * nothing about Options is customised, so a memoised render stays stable.
 */
export function customizeOptionsTabs(
	tabs: readonly ViewerOptionsTabDefinition[],
	resolved: ResolvedCustomization,
): readonly ViewerOptionsTabDefinition[] {
	if (
		resolved.hiddenOptionsPages.size === 0 &&
		resolved.hiddenOptionsSections.size === 0 &&
		resolved.hiddenSettings.size === 0 &&
		Object.keys(resolved.lockedSettings).length === 0
	) {
		return tabs;
	}
	const result: ViewerOptionsTabDefinition[] = [];
	for (const tab of tabs) {
		if (!isOptionsPageVisible(resolved, tab.id)) {
			continue;
		}
		const sections = tab.sections
			.map((section) => customizeSection(tab.id, section, resolved))
			.filter((section): section is ViewerOptionsSection => section !== null);
		if (sections.length === 0 && tab.sections.length > 0 && !tab.custom) {
			continue;
		}
		result.push({ ...tab, sections });
	}
	return result;
}

/**
 * Drop hidden entries from a menu and repair its separators: a group that
 * lost its first entry hands the rule to its next survivor, and the menu never
 * starts with a rule.
 */
export function filterMenuEntries<E extends { id: string; separatorBefore?: boolean }>(
	entries: readonly E[],
	hidden: ReadonlySet<string>,
): E[] {
	const result: E[] = [];
	let pendingSeparator = false;
	for (const entry of entries) {
		if (hidden.has(entry.id)) {
			pendingSeparator ||= entry.separatorBefore === true;
			continue;
		}
		const separatorBefore =
			result.length > 0 && (entry.separatorBefore === true || pendingSeparator);
		pendingSeparator = false;
		result.push(
			separatorBefore === (entry.separatorBefore === true) ? entry : { ...entry, separatorBefore },
		);
	}
	return result;
}

/** The element context menu after the host's customisation (empty when disabled). */
export function customizeContextMenuEntries(
	entries: readonly ContextMenuEntry[],
	resolved: ResolvedCustomization,
	context?: HostElementMenuContext,
): CustomizedContextMenuEntry[] {
	if (!resolved.elementMenuEnabled) {
		return [];
	}
	const built = filterMenuEntries(entries, resolved.hiddenElementCommands);
	return context
		? withHostMenuCommands(
				built,
				resolved.extraElementCommands ?? [],
				Object.freeze({ ...context, elementIds: Object.freeze([...context.elementIds]) }),
			)
		: built;
}

/** The empty-canvas context menu after the host's customisation (empty when disabled). */
export function customizeCanvasContextMenuEntries(
	entries: readonly CanvasContextMenuEntry[],
	resolved: ResolvedCustomization,
	context?: HostCanvasMenuContext,
): CustomizedCanvasContextMenuEntry[] {
	if (!resolved.canvasMenuEnabled) {
		return [];
	}
	const built = filterMenuEntries(entries, resolved.hiddenCanvasCommands);
	return context
		? withHostMenuCommands(built, resolved.extraCanvasCommands ?? [], Object.freeze({ ...context }))
		: built;
}

/** True unless the host hid this File tab page. */
export function isBackstagePageVisible(
	resolved: ResolvedCustomization,
	page: BackstagePage,
): boolean {
	return !resolved.hiddenBackstagePages.has(page);
}

/** Filter any `{ id: BackstagePage }` list (the nav rail) down to visible pages. */
export function customizeBackstageNav<T extends { id: BackstagePage }>(
	items: readonly T[],
	resolved: ResolvedCustomization,
): T[] {
	return items.filter((item) => isBackstagePageVisible(resolved, item.id));
}

/** One File tab nav entry: a built-in page, or a host page (`host` set). */
export interface BackstageNavEntry {
	id: string;
	label: string;
	/** The i18n key of a built-in page's label; host labels are used as given. */
	labelKey?: string;
	group?: 'main' | 'footer';
	/** Set for a host page; mount its body as region `backstage.host.<id>`. */
	host?: HostBackstagePage;
}

/**
 * The File tab nav a binding renders: the visible built-in pages, then each
 * host page after the last built-in page of its group.
 */
export function backstageNavEntries<
	T extends { id: BackstagePage; label: string; labelKey?: string; group?: 'main' | 'footer' },
>(items: readonly T[], resolved: ResolvedCustomization): BackstageNavEntry[] {
	const entries: BackstageNavEntry[] = customizeBackstageNav(items, resolved).map((item) => ({
		...item,
	}));
	return placeHostBackstagePages(entries, resolved.hostBackstagePages, (page) => ({
		id: hostBackstageItemId(page.id),
		label: page.label,
		group: page.group ?? 'main',
		host: page,
	}));
}

/** What the binding knows about the open deck that the customisation does not. */
export interface BackstageCardGate {
	/**
	 * The binding's own edit state (its read-only prop, Protected View, ...),
	 * combined with the host's `capabilities.edit`. Omitted means editable.
	 */
	canEdit?: boolean | undefined;
	/** Whether the open deck has macros; `false` removes Save as .pptm, omitted keeps it. */
	hasMacros?: boolean | undefined;
}

/**
 * The cards whose command changes the file: Protect Presentation, Embed Fonts
 * and Version History (whose Restore replaces the open deck). A read-only deck
 * leaves them out, as the quick-access overflow menu does
 * (`isOverflowMenuEntryAvailable`); Inspect and Digital Signatures stay, since
 * their dialogs open read-only.
 */
export const FILE_CHANGING_BACKSTAGE_CARDS: ReadonlySet<BackstageCardId> = new Set<BackstageCardId>(
	['protect', 'embedFonts', 'versionHistory'],
);

/** True when the File tab offers card `id` for this customisation and deck. */
export function isBackstageCardAvailable(
	resolved: ResolvedCustomization,
	id: BackstageCardId,
	gate: BackstageCardGate = {},
): boolean {
	if (resolved.hiddenBackstageCards.has(id)) {
		return false;
	}
	if (FILE_CHANGING_BACKSTAGE_CARDS.has(id)) {
		return gate.canEdit !== false && isEditingAllowed(resolved);
	}
	return id !== 'saveAsPptm' || gate.hasMacros !== false;
}

/**
 * Filter a page's action cards down to the ones the host kept and the deck
 * allows: a read-only deck (`gate.canEdit` false or `capabilities.edit:
 * false`) drops the cards that change the file, and a deck without macros
 * drops Save as .pptm.
 */
export function customizeBackstageCards<T extends Pick<BackstageCard, 'id'>>(
	cards: readonly T[],
	resolved: ResolvedCustomization,
	gate: BackstageCardGate = {},
): T[] {
	return cards.filter((card) => isBackstageCardAvailable(resolved, card.id, gate));
}
