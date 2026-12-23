/**
 * The `a:tcPr/a:blipFill` of a table cell filled with a picture in the editor (Table Design >
 * Shading > Picture). A picture the file came with has `backgroundImageFillPath` and keeps its
 * authored fill; only a picture given as data is written here.
 *
 * @module table-cell-picture-save
 */
import type { PptxTableCellStyle, XmlObject } from '../../types';
import { ensureXmlChildOrCreate, xmlChild } from '../../utils/xml-access';
import type { PictureFillSaveContext } from './save-picture-fill';
import { writeNewShapePictureFill } from './save-picture-fill';

/** Brings the picture fill of one cell up to date, before its other properties are written. */
export type CellPictureWriter = (xmlCell: XmlObject, style: PptxTableCellStyle | undefined) => void;

/**
 * A writer for the cells of one table. Cells filled with the same picture share its relationship.
 * `written` holds the fills this session wrote, so that one is dropped again when an undo leaves
 * the cell without any fill; a fill the file came with is never dropped here.
 */
export function cellPictureWriter(
	ctx: PictureFillSaveContext,
	written: WeakSet<object>,
): CellPictureWriter {
	const embedded = new Map<string, string>();
	const pictures: PictureFillSaveContext = {
		...ctx,
		embed: (dataUrl, current) => {
			const id = embedded.get(dataUrl) ?? ctx.embed(dataUrl, current);
			if (id) embedded.set(dataUrl, id);
			return id;
		},
	};
	return (xmlCell, style) => {
		if (style?.fillMode !== 'image') {
			const tcPr = xmlChild(xmlCell, 'a:tcPr');
			const fill = xmlChild(tcPr, 'a:blipFill');
			if (tcPr && fill && written.has(fill)) delete tcPr['a:blipFill'];
			return;
		}
		if (style.backgroundImageFillPath || !style.backgroundImageFillData) return;
		const tcPr = ensureXmlChildOrCreate(xmlCell, 'a:tcPr');
		writeNewShapePictureFill(
			tcPr,
			{ fillMode: 'image', fillImageUrl: style.backgroundImageFillData },
			pictures,
		);
		const fill = xmlChild(tcPr, 'a:blipFill');
		if (fill) written.add(fill);
	};
}
