import { isStCombineBrackets, type StCombineBrackets } from './generated/wml-simple-types';
import { parseInteger, parseOnOff } from './simple-types';
import { getW, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

export interface EastAsianLayout {
	id?: number;
	combine?: boolean;
	combineBrackets?: StCombineBrackets;
	vert?: boolean;
	vertCompress?: boolean;
}

const flags = ['combine', 'vert', 'vertCompress'] as const;
export const eastAsianAttributes = /* @__PURE__ */ (() => ['id', 'combineBrackets', ...flags])();

export function readEastAsianLayout(node: XmlElement): EastAsianLayout | undefined {
	const result: EastAsianLayout = {};
	const id = getW(node, 'id');
	if (id !== undefined) {
		const parsed = parseInteger(id);
		if (parsed === undefined) return undefined;
		result.id = parsed;
	}
	const brackets = getW(node, 'combineBrackets');
	if (brackets !== undefined) {
		if (!isStCombineBrackets(brackets)) return undefined;
		result.combineBrackets = brackets;
	}
	for (const key of flags) {
		const raw = getW(node, key);
		if (raw === undefined) continue;
		const parsed = parseOnOff(raw);
		if (parsed === undefined) return undefined;
		result[key] = parsed;
	}
	return result;
}

export function writeEastAsianLayout(doc: XmlDocument, layout: EastAsianLayout): XmlElement {
	const node = makeW(doc, 'eastAsianLayout');
	for (const key of ['id', 'combineBrackets', ...flags] as const) {
		const value = layout[key];
		if (value !== undefined)
			node.setAttributeNS(
				WORD_NS,
				`w:${key}`,
				String(typeof value === 'boolean' ? Number(value) : value),
			);
	}
	return node;
}
