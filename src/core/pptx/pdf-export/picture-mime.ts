import { parseDataUrlHeader } from '../../opc/safe-resource-url';

/** PNG and JPEG can go straight to the PDF painter; older rasters need preparation. */
export function pptxPdfPictureKind(url: string | undefined): 'direct' | 'legacy' | undefined {
	const header = parseDataUrlHeader(url);
	if (!header?.base64) return undefined;
	if (/^image\/(?:png|jpe?g)$/u.test(header.mime)) return 'direct';
	if (/^image\/(?:bmp|x-ms-bmp|tiff?|gif)$/u.test(header.mime)) return 'legacy';
	return undefined;
}
