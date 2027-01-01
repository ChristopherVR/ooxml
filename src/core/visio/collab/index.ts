// Real-time collaboration for Visio drawings (`ooxml-core/visio/collab`): the Yjs mapping of a
// VSDX package (pages, shapes and connects as keyed entries, every other part verbatim) and the
// binding that keeps an editor and a shared drawing in step. See docs/shared/collab.md.
import type { LinkedMerger } from './linked-merger';
import type {
	mergeDrawingSnapshots as MergeDrawingSnapshots,
	replayChanges as ReplayChanges,
} from './merge-snapshots';

export {
	VISIO_EDIT_ORIGIN,
	VISIO_FIXUP_ORIGIN,
	VISIO_SYNC_ORIGIN,
	bindDrawingSession,
	type DrawingBinding,
	type DrawingBindingOptions,
	type DrawingChange,
	type DrawingCollabHost,
	type DrawingEditor,
} from './bind';
export { composeDrawing, type ComposedDrawing } from './compose';
export type { DataLinkConflict } from './recordsets';
export type { DrawingChanges } from './compare-drawings';
export type { DrawingLink } from './drawing-link';
export { applyFixups } from './fixups';
export { DrawingKeys } from './keys';
export type { LinkedMerger } from './linked-merger';
export type { CarriedLinks } from './merge-snapshots';
export {
	readSharedDrawing,
	type ResolvedDrawing,
	type ResolvedPage,
	type ResolvedShape,
} from './read';
export {
	BLOBS,
	BODIES,
	CELLS,
	COMMENTS,
	CONNECTS,
	DEAD,
	MASTERS,
	MEDIA,
	META,
	PAGES,
	PARTS,
	RENUM,
	ROW_MAPS,
	SCHEMA_VERSION,
	SHAPES,
	SchemaVersionError,
	isSharedDrawingEmpty,
	sharedDrawing,
	type SharedDrawing,
} from './schema';
export { snapshotDrawing, type DrawingSnapshot } from './snapshot';
export { writeSharedDrawing } from './write';
/** Combines independent saved edits of one drawing; its code loads with the first call. */
export const mergeDrawingSnapshots: typeof MergeDrawingSnapshots = async (...args) =>
	(await import('./on-demand')).mergeDrawingSnapshots(...args);
/** The same merge for an editor that shows others' changes: it knows its shapes in the results. */
export const createLinkedMerger = async (): Promise<LinkedMerger> =>
	(await import('./on-demand')).createLinkedMerger();
/** Makes the changes between two versions again in a third one, for undo after a remote change. */
export const replayChanges: typeof ReplayChanges = async (...args) =>
	(await import('./on-demand')).replayChanges(...args);
