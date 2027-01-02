// Whether the embedded documents and 3D models of a sheet still fit in a shared workbook.
import type { EmbeddedObjectUpdate } from '../edit/local-object';
import type { DrawingObject, EmbeddedDocumentObject, Workbook } from '../model';
import { type AssetCodecs, type AssetDrawing, pendingAsset, SheetAllowance } from './asset-share';
import { lateKitFor } from './late';
import { objectDetails } from './object-share';

export const isAssetDrawing = (drawing: DrawingObject | undefined): drawing is AssetDrawing =>
	drawing?.kind === 'embeddedObject' || drawing?.kind === 'model3d';

const details = (workbook: Workbook, drawing: AssetDrawing, update?: EmbeddedObjectUpdate) =>
	drawing.kind === 'model3d'
		? lateKitFor('models')?.modelDetails(workbook, drawing)
		: objectDetails(workbook, drawing, update);

/**
 * Reserve space for the other drawings first. Growing the first must not displace the last. What
 * tells about 3D models loads with the first of them: until then the room is what decides.
 */
export function sharedObjectAccepted(
	workbook: Workbook,
	object: AssetDrawing,
	update?: EmbeddedObjectUpdate,
): boolean {
	if (object.kind === 'model3d' && !lateKitFor('models')) return true;
	const candidate = details(workbook, object, update);
	if (!candidate) return false;
	const sheet = workbook.sheets.find((s) => s.drawings.includes(object));
	const space = new SheetAllowance();
	for (const other of sheet?.drawings ?? []) {
		if (other === object || !isAssetDrawing(other) || pendingAsset(other) === 'limit') continue;
		const entry = details(workbook, other);
		if (entry && !space.take(entry.bytes)) return false;
	}
	return space.take(candidate.bytes);
}

export const OBJECT_UPDATE_REFUSED =
	'This change to the embedded file cannot be shared. Save a copy to keep your edits.';
export const OBJECT_UPDATE_PENDING =
	'The latest shared file is unavailable. Save a copy to keep your edits or try again later.';

/** Whether a room can carry this extended chart as it is. */
export function sharedChartExAccepted(workbook: Workbook, drawing: DrawingObject): boolean {
	const sheet =
		workbook.sheets.find(({ drawings }) => drawings.includes(drawing)) ?? workbook.sheets[0]!;
	const kit = lateKitFor('chartex');
	if (!kit) return true;
	return (
		kit.specs.chartex({ workbook, files: { sheet } } as AssetCodecs).encode(drawing) !== undefined
	);
}

/** Turning a shared object into a local one would delete it for the other authors. */
export function checkSharedObjectUpdate(
	workbook: Workbook,
	object: EmbeddedDocumentObject,
	update: EmbeddedObjectUpdate,
): void {
	if (pendingAsset(object)) throw new RangeError(OBJECT_UPDATE_PENDING);
	if (details(workbook, object) && !sharedObjectAccepted(workbook, object, update))
		throw new RangeError(OBJECT_UPDATE_REFUSED);
}
