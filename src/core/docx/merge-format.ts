// How the parts of a Word file are merged (`opc/merge-graph.ts`).
import { coreProperties, settleProperties } from '../opc/merge-core-properties';
import type { MergeFormat } from '../opc/merge-formats';
import { allElements, relationIds, type PartGraph, type Version } from '../opc/merge-refs';
import type { MergeOverlapStep } from '../text/merge-overlap';
import { decodeXmlPartText } from '../xml/decode';
import { buildXml, elements, parseXml } from '../xml/xml';
import {
	ENTRY_PARTS,
	hasEntries,
	markEntries,
	settleEntries,
	settleEntryIds,
} from './merge-entries';
import { mendText } from './merge-mend';
import { wordMergeOptions } from './merge-options';
import { partStep, wordFaults, wordOverlapRules } from './merge-overlap-rules';

const MERGED =
	/^word\/(?:document\d*|header\d*|footer\d*|footnotes|endnotes|comments|commentsExtended|commentsIds|commentsExtensible|people|styles|numbering)\.xml$/u;
const MAIN = /^word\/document\d*\.xml$/u;
const NAMED_LIKE = /^word\/(?:header|footer)\d*\.xml$/u;
/** What in the settings changes whenever someone saves, or only says how the file was looked at. */
const SESSION = new Set(['rsids', 'zoom', 'proofState']);
/** Parts that depend on what the text refers to come after it. */
const LAST = [
	'footnotes',
	'endnotes',
	'comments',
	'commentsExtended',
	'commentsIds',
	'commentsExtensible',
	'styles',
	'numbering',
];

/** The headers and footers of a version with the sections and pages that use each. */
function headersOf(graph: PartGraph, version: Version) {
	const pack = graph.versions[version];
	const uses = new Map<string, string[]>();
	for (const path of pack.names) if (NAMED_LIKE.test(path)) uses.set(path, []);
	const main = pack.names.find((path) => MAIN.test(path));
	const links = new Map(main ? pack.links(main).map((link) => [link.id, link.path]) : []);
	const root = main && pack.doc(main).documentElement;
	const sections = (root ? allElements(root) : []).filter((node) => node.localName === 'sectPr');
	sections.forEach((section, at) => {
		for (const node of elements(section))
			for (const { value } of relationIds(node))
				uses
					.get(links.get(value) ?? '')
					?.push(`${node.localName} ${node.getAttributeNS(node.namespaceURI, 'type')} ${at}`);
	});
	return [...uses].map(([path, use]) => ({
		path,
		use,
		kind: path.replace(/\d*\.xml$/u, ''),
		digest: pack.digest(path, graph.isMergedPath),
	}));
}
type Header = ReturnType<typeof headersOf>[number];

/**
 * Headers and footers that a version saved under another name: Word numbers them anew. The same
 * content in the same sections comes first, then the same content, then the same sections.
 */
function pairHeaders(graph: PartGraph, version: 1 | 2): Map<string, string> {
	const pairs = new Map<string, string>();
	const [old, own] = [new Set(headersOf(graph, 0)), new Set(headersOf(graph, version))];
	const isUsedAlike = (a: Header, b: Header) => a.use.length > 0 && a.use.join() === b.use.join();
	const steps: ((a: Header, b: Header) => boolean)[] = [
		(a, b) => a.digest === b.digest && isUsedAlike(a, b),
		(a, b) => a.digest === b.digest,
		isUsedAlike,
		(a, b) => a.use.some((use) => b.use.includes(use)),
		(a, b) => a.path === b.path,
	];
	for (const isPair of steps)
		for (const header of own) {
			const same = [...old].filter((other) => other.kind === header.kind && isPair(header, other));
			// Of equal ones, that of the same name if there is one.
			const found = same.find(({ path }) => path === header.path) ?? same[0];
			if (!found) continue;
			pairs.set(header.path, found.path);
			own.delete(header);
			old.delete(found);
		}
	return pairs;
}

function sameSettings(bytes: readonly (Uint8Array | undefined)[]): 1 | 2 | undefined {
	const [base, mine, theirs] = bytes.map((part) => {
		if (!part) return undefined;
		const root = parseXml(decodeXmlPartText(part, true)).documentElement;
		for (const child of elements(root)) if (SESSION.has(child.localName)) root.removeChild(child);
		return buildXml(root);
	});
	if (mine === undefined || theirs === undefined) return undefined;
	return base === mine || mine === theirs ? 2 : base === theirs ? 1 : undefined;
}

export const wordFormat: MergeFormat = {
	isMerged: (path) => MERGED.test(path) || path === coreProperties.path,
	owns: (kind) =>
		kind === 'header' || kind === 'footer' || LAST.includes(kind) || kind === 'people',
	isMany: (path) => NAMED_LIKE.test(path),
	isIdentified: (path) => NAMED_LIKE.test(path),
	pair: pairHeaders,
	prepare: settleEntryIds,
	annotate: markEntries,
	options: (logical) =>
		logical === coreProperties.path ? coreProperties.options : wordMergeOptions,
	rules: (logical, run) =>
		logical === coreProperties.path
			? coreProperties.rules
			: wordOverlapRules(run.shownPath(logical), run, logical),
	place: (path): MergeOverlapStep[] => [partStep(path)],
	order: (kind) => LAST.indexOf(kind),
	// Without a reference there is no note: the text decides, whichever version has the part.
	isKept: (path) => ENTRY_PARTS.has(path),
	settled: (path, bytes) =>
		path === 'word/settings.xml' ? sameSettings(bytes) : settleProperties(path, bytes),
	hasInputs: hasEntries,
	inputs: settleEntries,
	finish: (logical, root) => {
		if (MERGED.test(logical.replace(/ \(\d\)$/u, ''))) mendText(root);
	},
	faults: (_logical, root) => wordFaults(root),
};
