import type { OfficeObjectPicture } from 'ooxml-core/office-object';
import { parseVsdx } from 'ooxml-core/visio';
import { exportPageSvg } from '../visio/export-svg';

/** The first page of a drawing, at its own size. Loaded with the first drawing that is embedded. */
export async function drawingPicture(bytes: Uint8Array): Promise<OfficeObjectPicture> {
	const { svg, width, height } = exportPageSvg(await parseVsdx(bytes));
	return { svg, widthPx: Math.round(width * 96), heightPx: Math.round(height * 96) };
}
