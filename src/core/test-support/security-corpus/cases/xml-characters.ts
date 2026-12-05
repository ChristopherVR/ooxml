import { encodeXmlTextValue } from '../../../pptx/core/utils/xml-entities';
import { buildXml, parseXml } from '../../../xml/index';
import type { SecurityCase } from '../case';

const wellFormed = (xml: string): boolean => {
	try {
		parseXml(xml);
		return true;
	} catch {
		return false;
	}
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'a character reference XML cannot carry in a source part never makes a saved part unreadable',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			// A lenient reader decodes `&#1;` into the model; written back raw it is not XML.
			const doc = parseXml('<a b="&#1;x">&#2;y&#xB;z</a>');
			const kept = buildXml(doc);
			const pptxText = `<t>${encodeXmlTextValue('p\u0001q')}</t>`;
			return { kept, keptReadable: wellFormed(kept), pptxText, pptxReadable: wellFormed(pptxText) };
		},
		expected: {
			kept: '<a b="x">yz</a>',
			keptReadable: true,
			pptxText: '<t>pq</t>',
			pptxReadable: true,
		},
	},
];
