import type { VisioShapeLocks } from './model';

/**
 * The check boxes of Visio's Protection dialog in its order, with the ShapeSheet cell of each.
 * https://support.microsoft.com/en-us/visio/protection-dialog-box
 * https://learn.microsoft.com/en-us/office/client-developer/visio/protection-section
 */
export const VISIO_LOCK_CELLS = {
	width: 'LockWidth',
	height: 'LockHeight',
	aspect: 'LockAspect',
	moveX: 'LockMoveX',
	moveY: 'LockMoveY',
	rotate: 'LockRotate',
	begin: 'LockBegin',
	end: 'LockEnd',
	text: 'LockTextEdit',
	format: 'LockFormat',
	select: 'LockSelect',
	delete: 'LockDelete',
	groupFormat: 'LockFromGroupFormat',
	themeColors: 'LockThemeColors',
	themeEffects: 'LockThemeEffects',
	themeConnectors: 'LockThemeConnectors',
	themeFonts: 'LockThemeFonts',
	themeIndex: 'LockThemeIndex',
} as const satisfies Record<keyof VisioShapeLocks, string>;

export type VisioShapeLock = keyof VisioShapeLocks;
export const VISIO_LOCKS = Object.keys(VISIO_LOCK_CELLS) as VisioShapeLock[];
