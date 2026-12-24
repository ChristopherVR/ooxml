import { hasTextProperties, type PptxElement } from '../../types';
import { flattenElementsDeep } from '../../utils/flatten-elements';

/**
 * Reads the pictures that fill text runs (`a:rPr/a:blipFill`) of one slide, for a load that
 * decodes its pictures: parsing leaves `textFillBlipUrl` at the archive path, which a host
 * otherwise resolves itself (`editor/loader/text-fill-image-paths.ts`). A run whose picture
 * cannot be read keeps the path.
 */
export async function enrichTextPictureFills(
	elements: readonly PptxElement[],
	getImageData: (imagePath: string) => Promise<string | undefined>,
): Promise<void> {
	for (const element of flattenElementsDeep(elements)) {
		if (!hasTextProperties(element)) continue;
		for (const { style } of element.textSegments ?? []) {
			const path = style?.textFillBlipUrl;
			if (!path || /^(?:data|blob|https?):/iu.test(path)) continue;
			try {
				style.textFillBlipUrl = (await getImageData(path)) ?? path;
			} catch {
				// Non-critical: the run is drawn in its plain colour.
			}
		}
	}
}
