import type { PptxElement, XmlObject } from '../types';

/** The name of an element: what the model has, else what its own markup says (a video has no other). */
export function elementName({ name, rawXml }: PptxElement): string | undefined {
	if (name) return name;
	for (const value of Object.values(rawXml ?? {})) {
		const holder = value as XmlObject | null | undefined;
		const properties = (holder?.['p:cNvPr'] ?? holder?.['p14:cNvPr']) as XmlObject | undefined;
		if (properties?.['@_name']) return String(properties['@_name']);
	}
	return undefined;
}
