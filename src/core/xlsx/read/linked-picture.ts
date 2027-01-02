// A worksheet picture whose image is a link (`a:blip r:link`), not a part of the package.
import { parseTransform } from '../../drawingml/drawing-geometry';
import { parsePictureCrop } from '../../drawingml/picture-crop';
import type { Relationship } from '../../opc/index';
import { linkedPictureAddress } from '../../opc/picture-address';
import { NS, first, relAttr, type XmlElement } from '../../xml/index';
import type { LinkedPicture } from '../model';
import { readPictureFrameLook } from './drawing-frames';
import { att } from './xml-util';

/** Reads where a linked `xdr:pic` points and how it is placed. Requests nothing. */
export function readLinkedPicture(
	content: XmlElement,
	rels: ReadonlyMap<string, Relationship>,
	nonVisual: XmlElement | undefined,
): LinkedPicture | undefined {
	const fill = first(content, 'blipFill', NS.xdr);
	const url = linkedPictureAddress(rels.get(relAttr(first(fill, 'blip', NS.a), 'link') ?? ''));
	return url ? linkedPictureAt(url, content, nonVisual) : undefined;
}

/** How the `xdr:pic` of the picture at `url`, a checked address, is placed. */
export function linkedPictureAt(
	url: string,
	content: XmlElement,
	nonVisual: XmlElement | undefined,
): LinkedPicture {
	const fill = first(content, 'blipFill', NS.xdr);
	const crop = parsePictureCrop(fill);
	const transform = parseTransform(first(first(content, 'spPr', NS.xdr), 'xfrm', NS.a));
	const description = att(nonVisual, 'descr') || att(nonVisual, 'name');
	return {
		url,
		...(crop ? { crop } : {}),
		...(transform?.rotation ? { rotation: transform.rotation } : {}),
		...(transform?.flipHorizontal ? { flipH: true } : {}),
		...(transform?.flipVertical ? { flipV: true } : {}),
		...(description ? { description } : {}),
		frame: readPictureFrameLook(content),
	};
}
