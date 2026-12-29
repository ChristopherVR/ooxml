/**
 * The `a:tcPr/a:blipFill` of a table cell filled with a picture in the editor (Table Design >
 * Shading > Picture), and the `a:tblPr/a:blipFill` of a table background picture. A picture the
 * file came with has an archive path and keeps its authored fill; only a picture given as data is
 * written here.
 *
 * @module table-cell-picture-save
 */
import type { ParsedTableStyleImage, PptxTableCellStyle, XmlObject } from '../../types';
import { ensureXmlChildOrCreate, xmlChild } from '../../utils/xml-access';
import type { PictureFillSaveContext } from './save-picture-fill';
import { writeNewShapePictureFill } from './save-picture-fill';

/** Brings the picture fill of one cell up to date, before its other properties are written. */
export interface CellPictureWriter {
	(xmlCell: XmlObject, style: PptxTableCellStyle | undefined): void;
	/** The same for the table's own background on its `a:tblPr`. */
	background(tblPr: XmlObject, image: ParsedTableStyleImage | undefined): void;
}

/** A writer for the cells of one table. Cells filled with the same picture share its relationship. */
export function cellPictureWriter(ctx: PictureFillSaveContext): CellPictureWriter {
	const write = (
		target: XmlObject,
		data: string,
		tile?: PptxTableCellStyle['backgroundImageFillTile'],
		opacity?: number,
	) => {
		writeNewShapePictureFill(
			target,
			{
				fillMode: 'image',
				fillImageUrl: data,
				...(tile && { fillImageMode: 'tile', fillImageLayout: tile }),
			},
			ctx,
		);
		const blip = xmlChild(xmlChild(target, 'a:blipFill'), 'a:blip');
		if (blip && opacity !== undefined) {
			blip['a:alphaModFix'] = { '@_amt': String(Math.round(opacity * 100_000)) };
		}
	};
	const writer = (xmlCell: XmlObject, style: PptxTableCellStyle | undefined) => {
		if (style?.fillMode !== 'image') return;
		if (style.backgroundImageFillPath || !style.backgroundImageFillData) return;
		write(
			ensureXmlChildOrCreate(xmlCell, 'a:tcPr'),
			style.backgroundImageFillData,
			style.backgroundImageFillTile,
			style.backgroundImageFillOpacity,
		);
	};
	return Object.assign(writer, {
		background(tblPr: XmlObject, image: ParsedTableStyleImage | undefined) {
			if (!image?.data || image.path) return;
			write(tblPr, image.data);
		},
	});
}
