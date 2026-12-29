/**
 * The settings of Visio's Behavior dialog, each with its ShapeSheet cell, the value where nothing
 * sets it (recorded from Visio 16) and the largest it can have.
 * https://support.microsoft.com/en-us/visio/behavior-dialog-box
 * https://learn.microsoft.com/en-us/office/client-developer/visio/miscellaneous-section
 * https://learn.microsoft.com/en-us/office/client-developer/visio/group-properties-section
 */
export const VISIO_BEHAVIOR_CELLS = {
	noObjHandles: ['NoObjHandles', 0, 1],
	noCtlHandles: ['NoCtlHandles', 0, 1],
	noAlignBox: ['NoAlignBox', 0, 1],
	nonPrinting: ['NonPrinting', 0, 1],
	isDropSource: ['IsDropSource', 0, 1],
	/** 0 as the group says, 1 the shape only moves, 2 it scales with the group. */
	resizeMode: ['ResizeMode', 0, 2],
	/** 0 the group only, 1 the group first, 2 the members first. */
	selectMode: ['SelectMode', 1, 2],
	/** What the group draws itself: 0 hidden, 1 behind the members, 2 in front of them. */
	displayMode: ['DisplayMode', 2, 2],
	isTextEditTarget: ['IsTextEditTarget', 1, 1],
	isSnapTarget: ['IsSnapTarget', 1, 1],
	isDropTarget: ['IsDropTarget', 0, 1],
} as const satisfies Record<string, readonly [cell: string, unset: number, most: number]>;

export type VisioBehavior = keyof typeof VISIO_BEHAVIOR_CELLS;
export const VISIO_BEHAVIORS = Object.keys(VISIO_BEHAVIOR_CELLS) as VisioBehavior[];
/** The settings that only a group has. */
export const VISIO_GROUP_BEHAVIORS: readonly VisioBehavior[] = [
	'selectMode',
	'displayMode',
	'isTextEditTarget',
	'isSnapTarget',
	'isDropTarget',
];
