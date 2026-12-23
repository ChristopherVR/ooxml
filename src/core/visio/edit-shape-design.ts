import { metadataText, target } from './edit-metadata-commands';
import { fail } from './package-common';
import { VISIO_LOCK_CELLS, VISIO_LOCKS, type VisioShapeLock } from './shape-locks';

/** The longest name Visio's Shape Name dialog takes. */
export const VISIO_SHAPE_NAME_LIMIT = 31;

/** Developer > Shape Name: the name of one shape, as the Drawing Explorer lists it. */
export interface VisioShapeNameEdit {
	type: 'set-shape-name';
	pageId: string;
	shapeId: string;
	name: string;
}
/** Developer > Protection: the locks to set or clear; those left out stay as they are. */
export interface VisioShapeProtectionEdit {
	type: 'set-shape-protection';
	pageId: string;
	shapeId: string;
	locks: Partial<Record<VisioShapeLock, boolean>>;
}
export type VisioShapeDesignEdit = VisioShapeNameEdit | VisioShapeProtectionEdit;

export const isVisioShapeDesignEdit = (edit: { type: string }): edit is VisioShapeDesignEdit =>
	edit.type === 'set-shape-name' || edit.type === 'set-shape-protection';

/**
 * Copy and validate a Shape Design edit. The name rules are those Microsoft documents:
 * https://support.microsoft.com/en-us/visio/shape-name-dialog-box
 */
export function snapshotShapeDesignEdit(edit: VisioShapeDesignEdit): VisioShapeDesignEdit {
	const ids = target(edit);
	if (edit.type === 'set-shape-name') {
		const name = metadataText(edit.name, true).trim();
		if (!name) fail('INVALID_EDIT', 'Type a name for the shape.');
		if (name.length > VISIO_SHAPE_NAME_LIMIT)
			fail('INVALID_EDIT', 'A shape name can have up to 31 characters.');
		if (name.startsWith('{')) fail('INVALID_EDIT', 'A shape name cannot start with {.');
		return { type: 'set-shape-name', ...ids, name };
	}
	const locks: VisioShapeProtectionEdit['locks'] = {};
	if (!edit.locks || typeof edit.locks !== 'object')
		fail('INVALID_EDIT', 'Shape protection needs the locks to change.');
	for (const [name, value] of Object.entries(edit.locks)) {
		if (!Object.hasOwn(VISIO_LOCK_CELLS, name) || typeof value !== 'boolean')
			fail('INVALID_EDIT', 'Unknown shape protection lock.');
	}
	for (const name of VISIO_LOCKS) {
		const value = edit.locks[name];
		if (value !== undefined) locks[name] = value;
	}
	return { type: 'set-shape-protection', ...ids, locks };
}
