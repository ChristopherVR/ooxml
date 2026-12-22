import { isFiniteNumber } from '../../../../units/finite';
import type { PptxImageLayout, XmlObject } from '../../types';
import { xmlChild, xmlHasChild } from '../../utils/xml-access';

const FLIPS = ['none', 'x', 'y', 'xy'] as const satisfies readonly PptxImageLayout['tileFlip'][];

/**
 * The tile fields of a picture's or a picture-filled shape's `a:tile`; none when it is stretched.
 * An attribute left out keeps its field out, except on a tile that says nothing (`<a:tile/>`): it
 * gets its default scale of 100%, or the picture would read as stretched.
 */
export function readPictureTile(
	blipFill: XmlObject | undefined,
	emuPerPx: number,
): Partial<PptxImageLayout> {
	// A tile without attributes parses to an empty string, not an object.
	if (!xmlHasChild(blipFill, 'a:tile')) return {};
	const tile = xmlChild(blipFill, 'a:tile');
	const fields: Partial<PptxImageLayout> = {};
	const number = (key: string) => Number.parseInt(String(tile?.[key] ?? ''), 10);
	const offsetX = number('@_tx');
	const offsetY = number('@_ty');
	const scaleX = number('@_sx');
	const scaleY = number('@_sy');
	if (isFiniteNumber(offsetX)) fields.tileOffsetX = offsetX / emuPerPx;
	if (isFiniteNumber(offsetY)) fields.tileOffsetY = offsetY / emuPerPx;
	if (isFiniteNumber(scaleX)) fields.tileScaleX = scaleX / 100000;
	if (isFiniteNumber(scaleY)) fields.tileScaleY = scaleY / 100000;
	const alignment = String(tile?.['@_algn'] ?? '').trim();
	if (alignment) fields.tileAlignment = alignment;
	const flip = FLIPS.find((value) => value === String(tile?.['@_flip'] ?? '').trim());
	if (Object.keys(fields).length === 0 && (flip === undefined || flip === 'none')) {
		fields.tileScaleX = 1;
		fields.tileScaleY = 1;
	}
	if (flip) fields.tileFlip = flip;
	return fields;
}
