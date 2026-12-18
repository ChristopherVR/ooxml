// Change Picture on a picture read from a document: the drawing keeps its XML (position, wrapping,
// effects, border, alt text, hyperlink) and only its `a:blip` points at the new media part. The
// old part is released, not deleted here: another picture may still use it (see prune-media.ts).
import { setSvgPictureRelationship } from '../drawingml/svg-picture';
import { saveEnvironmentOf } from '../opc/reproducible';
import type { InlineImage } from './model';
import type { RelationshipAllocator } from './relationship-allocator';
import { canReplacePictureImage } from './picture-change';
import { applyPictureCrop } from '../drawingml/picture-crop';
import { isElement, REL_NS, type XmlElement } from './xml';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const SVG_NS = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';

/** Removes the extension that holds `child`, and the extension list once it is empty. */
function removeExtension(blip: XmlElement, child: XmlElement): void {
	const extension = child.parentNode as XmlElement | null;
	const list = extension?.parentNode as XmlElement | null;
	if (!extension || !list) return;
	list.removeChild(extension);
	if (!Array.from(list.childNodes).some(isElement)) blip.removeChild(list);
}

/**
 * Points the picture's blip at `image`'s part when `image` is `base` with another image. Returns
 * false (changing nothing) for anything else, so the writer reports the unsupported replacement.
 */
export function retargetPicture(
	drawing: XmlElement,
	container: XmlElement | undefined,
	base: InlineImage,
	image: InlineImage,
	allocator: RelationshipAllocator | undefined,
): boolean {
	if (!allocator || drawing.localName !== 'drawing') return false;
	if (
		base.partName === image.partName ||
		!canReplacePictureImage(base) ||
		!canReplacePictureImage(image)
	)
		return false;
	const fill = drawing.getElementsByTagNameNS(PIC_NS, 'blipFill')[0];
	const blip = fill?.getElementsByTagNameNS(A_NS, 'blip')[0];
	if (!blip) return false;
	const released = (saveEnvironmentOf(drawing.ownerDocument).releasedMedia ??= new Set());
	blip.setAttributeNS(REL_NS, 'r:embed', allocator.addImage(image.partName));
	// A linked picture's source file is not the new image.
	const link = blip.getAttributeNS(REL_NS, 'link');
	if (link) {
		blip.removeAttributeNS(REL_NS, 'link');
		const described = allocator.describe(link);
		if (described) released.add(described);
	}
	// The layers of artistic effects, which Word would draw the old image from again.
	const layers = Array.from(blip.getElementsByTagName('*')).find(
		(node) => node.localName === 'imgProps',
	);
	if (layers) {
		for (const layer of Array.from(layers.getElementsByTagName('*'))) {
			const described = allocator.describe(layer.getAttributeNS(REL_NS, 'embed') ?? '');
			if (described) released.add(described);
		}
		removeExtension(blip, layers);
	}
	const svg = blip.getElementsByTagNameNS(SVG_NS, 'svgBlip')[0];
	if (image.svgPartName) setSvgPictureRelationship(blip, allocator.addImage(image.svgPartName));
	else if (svg) removeExtension(blip, svg);
	// A picture pasted from the clipboard carries no crop: what is drawn is the whole new image.
	if (!image.pictureFill && base.pictureFill?.crop) applyPictureCrop(fill, undefined);
	// The fallback for old readers shows the old image, as the fallback of changed ink would.
	for (const child of Array.from(container?.childNodes ?? []))
		if (isElement(child) && child.localName === 'Fallback') container!.removeChild(child);
	released.add(base.partName);
	if (base.svgPartName && base.svgPartName !== image.svgPartName) released.add(base.svgPartName);
	return true;
}
