// How the parts of a presentation are merged (`opc/merge-graph.ts`).
import { coreProperties, coreRules, settleProperties } from '../opc/merge-core-properties';
import type { MergeFormat } from '../opc/merge-formats';
import type { PartGraph } from '../opc/merge-refs';
import { mergeState } from '../xml/merge-overlap-content';
import { guardItems } from '../xml/merge-items';
import type { XmlMergeOptions } from '../xml/merge-three-way';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { pptxChildOrder } from './merge-child-order';
import {
	MAIN,
	isIdentified,
	isMany,
	pairParts,
	settleComments,
	settleSlideIds,
	slideNumbers,
} from './merge-ids';
import {
	markTargets,
	mendConnectors,
	presentationPlace,
	slideFaults,
	slideOverlapRules,
} from './merge-overlap-rules';
import { prepareSections, settleSections } from './merge-sections';

const MERGED =
	/^ppt\/(?:presentation|tableStyles|commentAuthors|authors|(?:slides\/slide|notesSlides\/notesSlide|slideMasters\/slideMaster|slideLayouts\/slideLayout|notesMasters\/notesMaster|handoutMasters\/handoutMaster)\d*|comments\/[^/]+)\.xml$/u;
const SHAPES = new Set(['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp', 'contentPart']);
const POSITIONAL = new Set(['txBody', 'p', 'r', 'fld', 'tbl', 'tr', 'tblGrid']);
const PROPERTIES = new Set(['rPr', 'pPr', 'defRPr', 'endParaRPr', 'tcPr']);
/** What a part says about its view or its editing history, not about the presentation. */
const SESSION = /^ppt\/(?:viewProps\.xml|revisionInfo\.xml|changesInfos\/)/u;
const namespace = (element: Element) => normalizeNamespaceUri(element.namespaceURI ?? '');

/** The attribute that identifies an entry of a list. */
const IDS: Readonly<Record<string, string>> = {
	sldId: 'id',
	sldMasterId: 'id',
	sldLayoutId: 'id',
	section: 'id',
	custShow: 'id',
	cmAuthor: 'id',
	author: 'id',
	reply: 'id',
	tblStyle: 'styleId',
	ext: 'uri',
};

function keyElement(element: Element, parent: Element): string | undefined {
	const name = element.localName;
	if (namespace(element) === NS.p && SHAPES.has(name)) {
		if (
			namespace(parent) !== NS.p ||
			(parent.localName !== 'spTree' && parent.localName !== 'grpSp')
		)
			return undefined;
		const id = element
			.getElementsByTagNameNS(element.namespaceURI ?? '', 'cNvPr')[0]
			?.getAttribute('id');
		return id ? `shape:${id}` : undefined;
	}
	if (name === 'cm') {
		const id = element.getAttribute('id');
		return id ?? `${element.getAttribute('authorId')}:${element.getAttribute('idx')}`;
	}
	// A row of a table has an id in its extensions since Office 2013.
	if (name === 'tr')
		return (
			Array.from(element.getElementsByTagName('*'))
				.find((node) => node.localName === 'rowId')
				?.getAttribute('val') ?? undefined
		);
	const id = Object.hasOwn(IDS, name) ? element.getAttribute(IDS[name]!) : null;
	return id ? `${name}:${id}` : undefined;
}

const options: XmlMergeOptions = {
	keyElement,
	uniqueNames(element) {
		const id = element.localName === 'cNvPr' && element.getAttribute('id');
		return id ? [`shape ${id}`] : [];
	},
	childOrder: pptxChildOrder,
	propertyGroup: (element) => namespace(element) === NS.a && PROPERTIES.has(element.localName),
	allowPositional: (parent) =>
		(namespace(parent) === NS.a || namespace(parent) === NS.p) && POSITIONAL.has(parent.localName),
	guardItems,
	allowResize: (_parent, child) =>
		namespace(child) === NS.a && (child.localName === 'p' || child.localName === 'r'),
	allowText: (element) => namespace(element) === NS.a && element.localName === 't',
	resolveAttribute: (name, [, local, remote]) =>
		name === 'lastIdx'
			? String(Math.max(Number(local) || 0, Number(remote) || 0))
			: mergeState(name, [local, remote]),
};

const numbers = new WeakMap<PartGraph, ReadonlyMap<string, number>>();
const numbersOf = (graph: PartGraph) => {
	const known = numbers.get(graph) ?? slideNumbers(graph);
	numbers.set(graph, known);
	return known;
};
const OWNED = new Set([
	...['slide', 'slideMaster', 'notesMaster', 'handoutMaster', 'notesSlide'],
	...['comments', 'commentAuthors', 'authors', 'tableStyles'],
]);

export const presentationFormat: MergeFormat = {
	isMerged: (path) => MERGED.test(path) || path === coreProperties.path,
	owns: (kind, owner) =>
		kind === 'slideLayout'
			? owner.startsWith('ppt/slideMasters/')
			: OWNED.has(kind) && (kind !== 'slide' || owner === MAIN),
	// A custom show names slides; it is not what keeps them.
	isLink: (element) => element.localName === 'sld',
	isMany,
	isIdentified,
	pair: pairParts,
	prepare(graph) {
		settleSlideIds(graph);
		settleComments(graph);
		prepareSections(graph);
	},
	annotate: markTargets,
	options: (logical) => (logical === coreProperties.path ? coreProperties.options : options),
	rules: (logical, run) =>
		logical === coreProperties.path
			? coreRules
			: slideOverlapRules(run.shownPath(logical), run, logical, numbersOf(run.graph).get(logical)),
	place: (path, owner, run) =>
		presentationPlace(path, owner && run.shownPath(owner), numbersOf(run.graph).get(owner)),
	order: (kind) => (kind === 'notesSlide' ? 1 : 0),
	settled: (path, bytes) => (SESSION.test(path) ? 2 : settleProperties(path, bytes)),
	finish(logical, root, run) {
		if (logical === MAIN) settleSections(root, run);
		else mendConnectors(root);
	},
	faults: (logical, root) =>
		/^ppt\/(?:slide|notes|handout)/u.test(logical) ? slideFaults(root) : [],
	unlink(element) {
		if (!/^(?:hlink\w*|sld)$/u.test(element.localName)) return false;
		element.parentNode!.removeChild(element);
		return true;
	},
};
