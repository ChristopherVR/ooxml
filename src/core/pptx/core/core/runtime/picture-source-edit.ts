import type { XmlObject } from '../../types';
import { ensureXmlChild } from '../../utils/xml-access';
import {
	attrByLocalName,
	blipExtensionEntries,
	childByLocalName,
	childrenByLocalName,
	localName,
} from './image-a14-xml';
import { SVG_BLIP_EXT_URI } from './picture-svg-blip';

export function pictureBlipFill(shape: XmlObject | undefined): XmlObject | undefined {
	return (
		childByLocalName(shape, 'blipFill') ??
		childByLocalName(childByLocalName(shape, 'spPr'), 'blipFill')
	);
}

/** Reuse the original picture tree, including non-visual properties and fill layout. */
export function rebindPictureBlip(shape: XmlObject, relationshipId: string): XmlObject | undefined {
	const edited = structuredClone(shape);
	const fill = pictureBlipFill(edited);
	// An authored `<a:blip/>` parses to text; without it here the caller would drop the whole shape.
	ensureXmlChild(fill, 'a:blip');
	const blip = childByLocalName(fill, 'blip');
	if (!blip) return undefined;
	for (const key of Object.keys(blip)) {
		if (key.startsWith('@_') && ['embed', 'link'].includes(localName(key.slice(2))))
			delete blip[key];
	}
	blip['@_r:embed'] = relationshipId;
	const extList = childByLocalName(blip, 'extLst');
	if (extList) {
		const extensions = childrenByLocalName(extList, 'ext');
		const remaining = extensions.filter((ext) => attrByLocalName(ext, 'uri') !== SVG_BLIP_EXT_URI);
		if (remaining.length !== extensions.length) {
			for (const key of Object.keys(extList)) {
				if (localName(key) === 'ext') delete extList[key];
			}
			if (remaining.length) extList['a:ext'] = remaining;
		}
	}
	return edited;
}

/** Find the embedded SVG in a picture's standard SVG extension, without touching linked variants. */
export function embeddedSvgBlip(blip: XmlObject): XmlObject | undefined {
	for (const ext of blipExtensionEntries(blip)) {
		if (attrByLocalName(ext, 'uri') === SVG_BLIP_EXT_URI) {
			const svg = childByLocalName(ext, 'svgBlip');
			if (typeof svg?.['@_r:embed'] === 'string') return svg;
		}
	}
	return undefined;
}
