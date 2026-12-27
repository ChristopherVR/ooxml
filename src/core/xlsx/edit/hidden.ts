// The visibility of a drawing in the markup that is kept of it.
import { NS, buildXml, elements, parseXml } from '../../xml/index';

/** Sets or clears `hidden` on the first non-visual properties of a kept anchor's content. */
export function patchHidden(xml: string, hidden: boolean): string {
	const doc = parseXml(xml);
	const frame = elements(doc.documentElement).find(
		(child) => !['from', 'to', 'ext', 'pos', 'clientData'].includes(child.localName),
	);
	// An mc:AlternateContent frame holds a Choice and a Fallback, each with its own properties.
	const roots = frame?.localName === 'AlternateContent' ? elements(frame) : frame ? [frame] : [];
	const all = roots
		.map((root) => root.getElementsByTagNameNS(NS.xdr, 'cNvPr')[0])
		.filter((node): node is Element => !!node);
	if (all.length === 0) return xml;
	for (const properties of all) {
		if (hidden) properties.setAttribute('hidden', '1');
		else properties.removeAttribute('hidden');
	}
	return buildXml(doc);
}
