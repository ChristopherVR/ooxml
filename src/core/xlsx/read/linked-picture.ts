// A worksheet picture whose image is a link (`a:blip r:link`), not a part of the package.
import { parseTransform } from '../../drawingml/drawing-geometry';
import { parsePictureCrop } from '../../drawingml/picture-crop';
import type { Relationship } from '../../opc/index';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { NS, first, relAttr, type XmlElement } from '../../xml/index';
import type { LinkedPicture } from '../model';
import { readPictureFrameLook } from './drawing-frames';
import { att } from './xml-util';

const MAX_ADDRESS = 2083;

/** Only an http(s) address of a bounded length, without a user name or password (which a tooltip
 * would show and a request would send); anything else is never offered for drawing. */
export function pictureAddress(raw: string): string | undefined {
	const text = raw.trim();
	if (!/^https?:\/\//i.test(text) || text.length > MAX_ADDRESS) return undefined;
	try {
		const url = new URL(text);
		return url.username || url.password ? undefined : url.href;
	} catch {
		return undefined;
	}
}

/** Reads where a linked `xdr:pic` points and how it is placed. Requests nothing. */
export function readLinkedPicture(
	content: XmlElement,
	rels: ReadonlyMap<string, Relationship>,
	nonVisual: XmlElement | undefined,
): LinkedPicture | undefined {
	const fill = first(content, 'blipFill', NS.xdr);
	const rel = rels.get(relAttr(first(fill, 'blip', NS.a), 'link') ?? '');
	const url =
		rel?.mode === 'External' && rel.type === RELATIONSHIP_TYPES.image
			? pictureAddress(rel.target)
			: undefined;
	if (!url) return undefined;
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
