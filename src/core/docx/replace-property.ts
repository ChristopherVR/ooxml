import { children, makeW, type XmlDocument, type XmlElement, WORD_NS } from './xml';

export type Attributes = Record<string, string | number | undefined>;

/** Replaces the `local` property: its attributes that have a value, or no property without any. */
export function replaceProperty(
	doc: XmlDocument,
	props: XmlElement,
	local: string,
	attributes: Attributes | false | undefined,
): XmlElement | undefined {
	for (const child of children(props, local)) props.removeChild(child);
	if (!attributes) return undefined;
	const element = makeW(doc, local);
	for (const [name, value] of Object.entries(attributes))
		if (value !== undefined) element.setAttributeNS(WORD_NS, `w:${name}`, String(value));
	return props.appendChild(element);
}

/** Replaces a toggle: on, explicitly off (`w:val="0"`, which cancels a style), or absent. */
export const replaceToggle = (
	doc: XmlDocument,
	props: XmlElement,
	local: string,
	value: boolean | undefined,
) => replaceProperty(doc, props, local, value !== undefined && { val: value ? undefined : '0' });
