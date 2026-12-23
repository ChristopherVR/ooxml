// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A picture whose image is a link (`a:blip r:link` to a web address), not a part of the package.
// Reading one requests nothing; whether a view may is the host's choice.
import { parsePictureCrop, type DrawingPictureCrop } from '../drawingml/picture-crop';
import { linkedPictureAddress, type Relationship } from '../opc/index';
import { getR, type XmlElement } from './xml';

export interface LinkedPicture {
	/** The `http:` or `https:` address of the image, without credentials. */
	url: string;
	/** The parts of the image cut off at each side, as fractions of it (`a:srcRect`). */
	crop?: DrawingPictureCrop;
}

/** Where a picture without an image of its own points, when that is a web address. */
export function readLinkedPicture(
	blip: XmlElement | undefined,
	rels: ReadonlyMap<string, Relationship>,
): LinkedPicture | undefined {
	const url = blip && linkedPictureAddress(rels.get(getR(blip, 'link') ?? ''));
	if (!url) return undefined;
	const crop = parsePictureCrop(blip.parentNode as XmlElement);
	return { url, ...(crop ? { crop } : {}) };
}
