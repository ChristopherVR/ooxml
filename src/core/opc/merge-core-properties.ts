// The merge of a file's title, author and other document properties, shared by every Office format.
import type { MergeOverlapStep } from '../text/merge-overlap';
import type { OverlapRules } from '../xml/merge-overlap-content';
import type { XmlMergeOptions } from '../xml/merge-three-way';
import { decodeXmlPartText } from '../xml/decode';
import { elements, parseXml } from '../xml/xml';

const CORE = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
/** What every save writes: that of the stored version stays. */
const SESSION = new Set(['modified', 'lastModifiedBy', 'revision', 'lastPrinted']);

const step = (name: string): MergeOverlapStep[] => [{ kind: 'settings', name }];
/** How overlaps of the core properties are named; apart, since `ooxml-core/opc` does not need it. */
export const coreRules: OverlapRules = {
	hasSeparateValues: true,
	unit: () => true,
	isList: () => false,
	isFixed: () => false,
	isParagraph: () => false,
	place: (element) => step(element.localName),
	whole: () => step('core properties'),
	text: (element) => element.textContent ?? '',
	isObject: () => false,
};
const options: XmlMergeOptions = {
	// An unordered set of singletons (xsd:all), so each is keyed by its name and different
	// properties can merge in any order.
	keyElement: (element, parent) =>
		parent.namespaceURI === CORE && parent.localName === 'coreProperties'
			? `${element.namespaceURI ?? ''}|${element.localName}`
			: undefined,
	resolveText: (_base, _local, remote) =>
		SESSION.has(remote.localName) ? (remote.textContent ?? '') : undefined,
};

export const coreProperties = { path: 'docProps/core.xml', options };

/** What a person can write in the extended properties; Office counts the rest on every save. */
const WRITTEN = new Set(['Company', 'Manager', 'HyperlinkBase', 'Template']);

/**
 * The version of `docProps` to take whole although both changed it: 1 for this device, 2 for the
 * stored one. Undefined where both changed something a person wrote.
 */
export function settleProperties(
	path: string,
	bytes: readonly (Uint8Array | undefined)[],
): 1 | 2 | undefined {
	if (/^docProps\/thumbnail\.\w+$/u.test(path)) return bytes[2] ? 2 : 1;
	if (path !== 'docProps/app.xml') return undefined;
	const [base, mine, theirs] = bytes.map((part) =>
		part
			? elements(parseXml(decodeXmlPartText(part, true)).documentElement)
					.filter(({ localName }) => WRITTEN.has(localName))
					.map(({ localName, textContent }) => `${localName}=${textContent}`)
					.sort()
					.join('\n')
			: '',
	);
	if (!bytes[2]) return 1;
	return mine === base || mine === theirs ? 2 : theirs === base && bytes[1] ? 1 : undefined;
}
