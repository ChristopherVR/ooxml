import { isAllowedResourceUrl } from '../../../opc/safe-resource-url';

/**
 * A picture relationship's target when it carries the picture itself (`data:image/...`), otherwise
 * `undefined`. Such a target becomes the picture's address in the model as it stands, so it has to
 * be a well-formed `data:` URL of an image type; any other is left out, as a linked picture is that
 * the host does not allow. The relationship itself stays in the file.
 */
export function inlinePictureTarget(target: string): string | undefined {
	return isAllowedResourceUrl(target, { kind: 'image' }) ? target : undefined;
}
