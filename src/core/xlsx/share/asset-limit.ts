// Whether the embedded documents and 3D models of a sheet still fit in a shared workbook.
import type { EmbeddedObjectUpdate } from '../edit/local-object';
import type { DrawingObject, EmbeddedDocumentObject, Workbook } from '../model';
import { type AssetDrawing, pendingAsset, SheetAllowance } from './asset-share';
import { isModel, modelDetails } from './model-share';
import { isObjectDrawing, objectDetails } from './object-share';

export const isAssetDrawing = (drawing: DrawingObject | undefined): drawing is AssetDrawing =>
	!!drawing && (isObjectDrawing(drawing) || isModel(drawing));

const details = (workbook: Workbook, drawing: AssetDrawing, update?: EmbeddedObjectUpdate) =>
	isModel(drawing) ? modelDetails(workbook, drawing) : objectDetails(workbook, drawing, update);

/** Reserve space for the other drawings first. Growing the first must not displace the last. */
export function sharedObjectAccepted(
	workbook: Workbook,
	object: AssetDrawing,
	update?: EmbeddedObjectUpdate,
): boolean {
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
