// The binding of a content control to custom XML (`w:dataBinding`, or `w15:dataBinding` on a
// repeating section or a rich text control), and the XPath forms that can be followed: an absolute
// path of child steps (`/a/b`, `/ns0:a/ns0:b[2]`), optionally ending in an attribute or `text()`.
import { WORD_2012_NS } from './content-control';
import { elements, WORD_NS, type XmlElement } from './xml';

export interface Binding {
	xpath: string;
	prefixes: Map<string, string>;
	storeItemId: string;
}

export interface Step {
	prefix: string;
	name: string;
	index: number;
}

export interface BindingPath {
	steps: Step[];
	attribute?: Step;
}

/** `xmlns:p='uri'` declarations of `w:prefixMappings`. */
function parsePrefixes(text: string | undefined): Map<string, string> {
	const map = new Map<string, string>();
	for (const match of (text ?? '').matchAll(/xmlns:([\w.-]+)\s*=\s*(?:'([^']*)'|"([^"]*)")/g))
		map.set(match[1]!, match[2] ?? match[3] ?? '');
	return map;
}

/** The binding element of a `w:sdtPr`. */
export const bindingElement = (sdtPr: XmlElement | undefined): XmlElement | undefined =>
	sdtPr &&
	elements(sdtPr).find(
		(node) =>
			node.localName === 'dataBinding' &&
			(node.namespaceURI === WORD_NS || node.namespaceURI === WORD_2012_NS),
	);

/** The binding a `w:sdtPr` holds. */
export function bindingOf(sdtPr: XmlElement | undefined): Binding | undefined {
	const element = bindingElement(sdtPr);
	const xpath = element?.getAttributeNS(WORD_NS, 'xpath');
	const storeItemId = element?.getAttributeNS(WORD_NS, 'storeItemID');
	if (!element || !xpath || !storeItemId) return undefined;
	const prefixes = parsePrefixes(element.getAttributeNS(WORD_NS, 'prefixMappings') ?? undefined);
	return { xpath, storeItemId, prefixes };
}

export function parseXPath(binding: Binding): BindingPath | undefined {
	const parts = binding.xpath.split('/');
	if (parts.shift() !== '' || !parts.length) return undefined;
	if (parts.at(-1) === 'text()') parts.pop();
	const parse = (raw: string, attribute: boolean): Step | undefined => {
		const match = /^(?:([A-Za-z_][\w.-]*):)?([A-Za-z_][\w.-]*)(?:\[(\d+)\])?$/.exec(raw);
		if (!match || (attribute && match[3])) return undefined;
		const [, prefix = '', name = '', index] = match;
		if (prefix && !binding.prefixes.has(prefix)) return undefined;
		return { prefix, name, index: index ? Number(index) : 1 };
	};
	const last = parts.at(-1);
	const attribute = last?.startsWith('@') ? parse(last.slice(1), true) : undefined;
	if (last?.startsWith('@')) {
		parts.pop();
		if (!attribute) return undefined;
	}
	const steps = parts.map((part) => parse(part, false));
	if (!steps.length || steps.some((step) => !step)) return undefined;
	return { steps: steps as Step[], ...(attribute ? { attribute } : {}) };
}
