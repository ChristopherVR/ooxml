// Change Picture on a picture read from a document: the drawing keeps its XML (position, wrapping,
// effects, border, alt text, hyperlink) and only its `a:blip` points at the new media part. The
// old part is released, not deleted here: another picture may still use it (see prune-media.ts).
import { setSvgPictureRelationship } from '../drawingml/svg-picture';
import { saveEnvironmentOf } from '../opc/reproducible';
import type { InlineImage } from './model';
import type { RelationshipAllocator } from './relationship-allocator';
import { REL_NS, type XmlElement } from './xml';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const SVG_NS = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';

/** A plain picture: no legacy VML, native object, shape, signature line or watermark behind it. */
function isPlainPicture(image: InlineImage): boolean {
	return Boolean(
		image.partName &&
		image.pictureFill &&
		!image.vmlFloat &&
		!image.vmlPicture &&
		!image.payload &&
		!image.shape &&
		!image.unsupported &&
		!image.ink &&
		!image.legacyInk &&
		!image.pictureWatermark &&
		!image.signatureLine &&
		!image.webVideo,
	);
}

/**
 * Points the picture's blip at `image`'s part when `image` is `base` with another image. Returns
 * false (changing nothing) for anything else, so the writer reports the unsupported replacement.
 */
export function retargetPicture(
	drawing: XmlElement,
	base: InlineImage,
	image: InlineImage,
	allocator: RelationshipAllocator | undefined,
): boolean {
	if (!allocator || drawing.localName !== 'drawing') return false;
	if (!isPlainPicture(base) || !isPlainPicture(image) || base.partName === image.partName)
		return false;
	const blip = drawing
		.getElementsByTagNameNS(PIC_NS, 'blipFill')[0]
		?.getElementsByTagNameNS(A_NS, 'blip')[0];
	if (!blip) return false;
	blip.setAttributeNS(REL_NS, 'r:embed', allocator.addImage(image.partName));
	// A linked picture's source file is not the new image.
	if (blip.hasAttributeNS(REL_NS, 'link')) blip.removeAttributeNS(REL_NS, 'link');
	const svg = blip.getElementsByTagNameNS(SVG_NS, 'svgBlip')[0];
	if (image.svgPartName) setSvgPictureRelationship(blip, allocator.addImage(image.svgPartName));
	else if (svg) {
		const extension = svg.parentNode as XmlElement | null;
		const list = extension?.parentNode as XmlElement | null;
		if (extension && list) {
			list.removeChild(extension);
			if (!list.firstChild) blip.removeChild(list);
		}
	}
	const released = (saveEnvironmentOf(drawing.ownerDocument).releasedMedia ??= new Set());
	released.add(base.partName);
	if (base.svgPartName && base.svgPartName !== image.svgPartName) released.add(base.svgPartName);
	return true;
}
