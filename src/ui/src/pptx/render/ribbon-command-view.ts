import type { RibbonControlId, RibbonGroupId } from './customization';

/** The rows of a split button's menu. Each one is sent as a `command-request` with its own id. */
export interface RibbonCommandMenu {
	/** Accessible name of the arrow and of its menu. */
	label: string;
	items: readonly { id: string; label: string; disabled?: boolean; title?: string }[];
}

/** The id of the arrow the ribbon section draws beside a command with a {@link RibbonCommandMenu}. */
export const ribbonMenuArrowId = (id: string): string => `${id}#menu`;

/** The catalogued rows of split buttons' menus, with the button each one is reached from. */
export const RIBBON_MENU_ROWS: ReadonlyMap<string, RibbonControlId> = new Map<
	RibbonControlId,
	RibbonControlId
>([
	['review.ink.deleteSlide', 'review.ink.hideInk'],
	['review.ink.deleteAll', 'review.ink.hideInk'],
]);

/** Commands that can have an arrow, for the rule that hides one with its command. */
export const RIBBON_SPLIT_COMMAND_IDS: ReadonlySet<string> = new Set(RIBBON_MENU_ROWS.values());

/** A host supplies translated labels and controlled state; shared owns markup. */
export interface RibbonCommandView {
	id: RibbonControlId;
	label: string;
	icon: string;
	title?: string;
	disabled?: boolean;
	active?: boolean;
	pressed?: boolean;
	expanded?: boolean;
	hidden?: boolean;
	compact?: boolean;
	/** Opens a menu or panel: draws PowerPoint's drop-down chevron after the label. */
	caret?: boolean;
	badge?: number;
	/** The drop-down half of a split button; the command itself still runs on a press. */
	menu?: RibbonCommandMenu;
	/** Commands with the same column share a vertical stack. */
	column?: number;
}

export interface RibbonGroupView {
	id: RibbonGroupId;
	label: string;
	commands: readonly RibbonCommandView[];
}

/**
 * Commands that open a menu, gallery or panel rather than acting at once.
 * PowerPoint draws a drop-down chevron on them; the shared command element reads
 * this set (or an explicit `caret` attribute) so every binding shows it without
 * wiring a per-command flag.
 */
export const RIBBON_MENU_COMMAND_IDS: ReadonlySet<string> = new Set<RibbonControlId>([
	'slideShow.startSlideShow.customShow',
	'record.camera.cameo',
	'record.manage.clear',
	'record.manage.reset',
	'review.accessibility.check',
	'review.language.language',
]);
