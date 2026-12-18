// What a repeating section's own properties say ([MS-DOCX] 2.6.2): its title and whether its items may be
// added and deleted. The model keeps them in the control's verbatim `w:sdtPr`, so they are read from
// there when they are asked for.
import { parseOnOff } from '../simple-types';
import { WORD_2012_NS } from '../content-control';
import type { ContentControl } from '../content-control-model';
import { elements, getW, parseXml, type XmlElement } from '../xml';

export interface RepeatingSectionProperties {
	/** `w15:sectionTitle`: what Word calls an item in the section's menu. */
	title?: string;
	/** `w15:doNotAllowInsertDeleteSection`: items can be neither added nor deleted. */
	fixedItems?: true;
}

/** The `w:sdtPr` of a control's verbatim properties; undefined when it has none that parse. */
export function controlProperties(control: ContentControl): XmlElement | undefined {
	if (!control.sourceXml) return undefined;
	try {
		return parseXml(control.sourceXml).documentElement ?? undefined;
	} catch {
		// Properties a host or a peer wrote: the control has none Word would read.
		return undefined;
	}
}

const child = (parent: XmlElement | undefined, local: string, ns: string) =>
	parent && elements(parent).find((node) => node.localName === local && node.namespaceURI === ns);

export function repeatingSectionProperties(control: ContentControl): RepeatingSectionProperties {
	const section = child(controlProperties(control), 'repeatingSection', WORD_2012_NS);
	const value = (local: string) => {
		const element = child(section, local, WORD_2012_NS);
		// Word writes the value as `w:val`.
		return element && (getW(element, 'val') ?? element.getAttributeNS(WORD_2012_NS, 'val') ?? '');
	};
	const title = value('sectionTitle');
	const fixed = value('doNotAllowInsertDeleteSection');
	return {
		...(title && { title }),
		...(fixed !== undefined && (parseOnOff(fixed || undefined) ?? true) && { fixedItems: true }),
	};
}
