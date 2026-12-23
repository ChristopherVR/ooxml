/**
 * The `a:tcPr/a:blipFill` of a table cell filled with a picture in the editor (Table Design >
 * Shading > Picture). A picture the file came with has `backgroundImageFillPath` and keeps its
 * authored fill; only a picture given as data is written here.
 *
 * @module table-cell-picture-save
 */
import type { PptxTableCellStyle, XmlObject } from '../../types';
import { ensureXmlChildOrCreate } from '../../utils/xml-access';
import type { PictureFillSaveContext } from './save-picture-fill';
import { writeNewShapePictureFill } from './save-picture-fill';

/** Brings the picture fill of one cell up to date, before its other properties are written. */
export type CellPictureWriter = (xmlCell: XmlObject, style: PptxTableCellStyle | undefined) => void;

/** A writer for the cells of one table. Cells filled with the same picture share its relationship. */
export function cellPictureWriter(ctx: PictureFillSaveContext): CellPictureWriter {
	return (xmlCell, style) => {
		if (style?.fillMode !== 'image') return;
		if (style.backgroundImageFillPath || !style.backgroundImageFillData) return;
		writeNewShapePictureFill(
			ensureXmlChildOrCreate(xmlCell, 'a:tcPr'),
			{ fillMode: 'image', fillImageUrl: style.backgroundImageFillData },
			ctx,
		);
	};
}
