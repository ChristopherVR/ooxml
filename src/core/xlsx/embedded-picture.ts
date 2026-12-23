// The pictures cells hold (Place in Cell), apart from the other rich values: a room needs only them.
import { inspectRasterImage, type RasterImageInfo } from '../drawingml/raster-image';
import { type Cell, isCellError, type Workbook } from './model';

/** The largest in-cell picture a collaboration room carries (`xlsx/collab`): 4 MiB. */
export const MAX_SHARED_CELL_PICTURE_BYTES = 4 * 1024 * 1024;
export interface EmbeddedCellPicture {
	readonly partName: string;
	readonly altText: string;
}

const inspected = new WeakMap<Uint8Array, RasterImageInfo | undefined>();
export function cellPictureInfo(bytes: Uint8Array): RasterImageInfo | undefined {
	if (!inspected.has(bytes)) {
		try {
			inspected.set(bytes, inspectRasterImage(bytes));
		} catch {
			inspected.set(bytes, undefined);
		}
	}
	return inspected.get(bytes);
}

export function embeddedPicture(workbook: Workbook, cell: Cell): EmbeddedCellPicture | undefined {
	if (cell.inCellPicture) return cell.inCellPicture;
	if (!isCellError(cell.value)) return undefined;
	const store = workbook.richValues;
	const index =
		cell.valueMetadata === undefined ? undefined : store?.byMetadata.get(cell.valueMetadata);
	return index === undefined ? undefined : store?.records[index]?.picture;
}
