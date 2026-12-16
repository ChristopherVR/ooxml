import { readStyleMetadata } from './style-metadata';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { CharacterStyleDefinition, RunStyleCatalog } from './run-style-model';
import { children, first, getW, parseXml, type XmlElement } from './xml';
import { parseRunProperties } from './run-properties';
import { inheritanceCycleEntries } from './style-inheritance';

const eastAsiaLanguageOf = (rPr: XmlElement | undefined) => getW(first(rPr, 'lang'), 'eastAsia');
const bidiLanguageOf = (rPr: XmlElement | undefined) => getW(first(rPr, 'lang'), 'bidi');

/** Parses `styles.xml`'s `rPrDefault` plus every character/paragraph style's `w:rPr`. */
export function parseRunStyleCatalog(xml: string | XmlElement): RunStyleCatalog {
	const root = typeof xml === 'string' ? parseXml(xml).documentElement : xml;
	const defaults = first(first(first(root, 'docDefaults'), 'rPrDefault'), 'rPr');
	const styles = Object.create(null) as Record<string, CharacterStyleDefinition>;
	const reservedStyleIds: string[] = [];
	for (const element of children(root, 'style')) {
		const type = getW(element, 'type');
		const id = getW(element, 'styleId');
		if (!id) continue;
		if (type !== 'character' && type !== 'paragraph') {
			if (type !== 'table') reservedStyleIds.push(id);
			continue;
		}
		const linkedStyle = getW(first(element, 'link'), 'val');
		const eastAsiaLanguage = eastAsiaLanguageOf(first(element, 'rPr'));
		const bidiLanguage = bidiLanguageOf(first(element, 'rPr'));
		styles[id] = {
			...readStyleMetadata(element, id),
			type,
			...(linkedStyle ? { linkedStyle } : {}),
			formatting: parseRunProperties(first(element, 'rPr')),
			...(eastAsiaLanguage ? { eastAsiaLanguage } : {}),
			...(bidiLanguage ? { bidiLanguage } : {}),
		};
	}
	const warnings = inheritanceCycleEntries(styles).map(
		(id) => `Character style inheritance cycle detected at "${id}"; cyclic inheritance is ignored.`,
	);
	const docDefaultsEastAsiaLanguage = eastAsiaLanguageOf(defaults);
	const docDefaultsBidiLanguage = bidiLanguageOf(defaults);
	return {
		docDefaults: parseRunProperties(defaults),
		...(defaults ? {} : { usesImplicitRunDefaults: true }),
		...(docDefaultsEastAsiaLanguage ? { docDefaultsEastAsiaLanguage } : {}),
		...(docDefaultsBidiLanguage ? { docDefaultsBidiLanguage } : {}),
		styles,
		...(reservedStyleIds.length && { reservedStyleIds }),
		warnings,
	};
}
