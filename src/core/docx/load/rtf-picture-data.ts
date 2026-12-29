import { dibToBmp } from '../../drawingml/dib-to-bmp';
import { rtfBinaryData, type RtfGroup } from './rtf-syntax';

/**
 * RTF stores a Windows bitmap without its file header. Both Word and mail need a complete file.
 * `accepts` checks that file: Word brings the full inspection, while the mail reader leaves it to
 * the printer's decoder, so that reading a message does not load the raster code.
 */
export function rtfPictureData(
	group: RtfGroup,
	limit: number,
	accepts: (bmp: Uint8Array) => boolean = () => true,
): Uint8Array | undefined {
	const data = rtfBinaryData(group, limit);
	if (!data || !group.items.some((item) => item.kind === 'control' && item.word === 'dibitmap'))
		return data;
	if (data.length + 14 > limit) return;
	const bmp = dibToBmp(data);
	return bmp && accepts(bmp) ? bmp : undefined;
}
