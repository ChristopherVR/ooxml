// What a choice between two versions of a presentation can be made for, how each place is called,
// and what must still be there once the choices are made.
import type { MergeRun } from '../opc/merge-graph';
import { VERSIONS, allElements, type PartGraph } from '../opc/merge-refs';
import type { MergeOverlapStep } from '../text/merge-overlap';
import { MERGED, STATE, type OverlapRules } from '../xml/merge-overlap-content';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { elements } from '../xml/xml';

const namespace = (node: Element) => normalizeNamespaceUri(node.namespaceURI ?? '');
const isDrawing = (node: Element) => namespace(node) === NS.a || namespace(node) === NS.p;
const SHAPES = new Set(['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp', 'contentPart']);
const FORMAT = new Set(['spPr', 'grpSpPr', 'bodyPr', 'tcPr']);
/** Entries of the lists beside the slides. */
const ENTRIES = new Set([
	...['sldId', 'sldMasterId', 'sldLayoutId', 'section', 'custShow'],
	...['tblStyle', 'cm', 'cmAuthor', 'author'],
]);
const LISTS = new Set([
	...['spTree', 'grpSp', 'txBody', 'tbl', 'sldIdLst', 'sldMasterIdLst', 'sldLayoutIdLst'],
	...['custShowLst', 'cmLst', 'cmAuthorLst', 'authorLst', 'tblStyleLst'],
]);
const FIXED = new Set([
	...['nvGrpSpPr', 'grpSpPr', 'bodyPr', 'lstStyle', 'tblPr', 'tblGrid', 'extLst'],
]);
const NUMBERED: Readonly<Record<string, MergeOverlapStep['kind']>> = {
	sldId: 'slide',
	sldMasterId: 'master',
	sldLayoutId: 'layout',
};
const PARTS: Readonly<Record<string, MergeOverlapStep['kind']>> = {
	slide: 'slide',
	notesSlide: 'notes',
	slideLayout: 'layout',
	slideMaster: 'master',
	notesMaster: 'master',
	handoutMaster: 'master',
};

const above = (node: Element, isIt: (element: Element) => boolean): Element | undefined => {
	for (let up: Node | null = node; up?.nodeType === 1; up = up.parentNode)
		if (isIt(up as Element)) return up as Element;
	return undefined;
};
const shapeOf = (node: Element) =>
	above(node, (up) => SHAPES.has(up.localName) && namespace(up) === NS.p);
const nameOf = (shape: Element) => {
	const own = allElements(shape).find((node) => node.localName === 'cNvPr');
	return own?.getAttribute('name') || own?.getAttribute('id') || '';
};
const numberIn = (node: Element) =>
	elements(node.parentNode as Element)
		.filter(({ localName }) => localName === node.localName)
		.indexOf(node) + 1;
const fileName = (path: string) => path.slice(path.lastIndexOf('/') + 1);

/** The slide, layout or master that a part is; `number` is the place of a slide in the show. */
function partPlace(path: string, number: number | undefined): MergeOverlapStep[] {
	const [, part = '', own] = /([A-Za-z]+)(\d*)\.xml$/u.exec(path) ?? [];
	const kind = PARTS[part];
	if (kind) return [{ kind, number: number ?? Number(own || 1) }];
	if (path.startsWith('ppt/comments/'))
		return [
			...(number === undefined ? [] : [{ kind: 'slide' as const, number }]),
			{ kind: 'comment' },
		];
	return [{ kind: 'settings', name: part }];
}

/** The place of a part that is only taken whole, in the slide that names it. */
export function presentationPlace(
	path: string,
	owner: string | undefined,
	number: number | undefined,
): MergeOverlapStep[] {
	const [, part = ''] = /([A-Za-z]+)\d*\.\w+$/u.exec(path) ?? [];
	const at =
		owner && PARTS[/([A-Za-z]+)\d*\.xml$/u.exec(owner)?.[1] ?? ''] ? partPlace(owner, number) : [];
	if (PARTS[part] && path.startsWith('ppt/')) return partPlace(path, number);
	if (path.includes('/media/')) return [...at, { kind: 'picture', name: fileName(path) }];
	if (/\/(?:charts|chartEx)\//u.test(path)) return [...at, { kind: 'chart' }];
	if (path.includes('/diagrams/')) return [...at, { kind: 'smartArt' }];
	if (path.includes('/embeddings/')) return [...at, { kind: 'object', name: fileName(path) }];
	if (path.startsWith('customXml/'))
		return [...at, { kind: 'data', name: path.slice('customXml/'.length) }];
	return [...at, { kind: 'settings', name: part || fileName(path) }];
}

export function slideOverlapRules(
	path: string,
	run: MergeRun,
	logical: string,
	number: number | undefined,
): OverlapRules {
	const whole = () => partPlace(path, number);
	const inTable = (element: Element): MergeOverlapStep[] => {
		const isA = (name: string) => (up: Element) => up.localName === name && namespace(up) === NS.a;
		const [row, cell] = [above(element, isA('tr')), above(element, isA('tc'))];
		return [
			...(row ? [{ kind: 'row' as const, number: numberIn(row) }] : []),
			...(cell ? [{ kind: 'column' as const, number: numberIn(cell) }] : []),
		];
	};
	return {
		unit(element) {
			const name = element.localName;
			if (ENTRIES.has(name)) return true;
			// The timing, transition or background of a slide, and each setting of the presentation.
			const parent = element.parentNode as Element | null;
			const root = element.ownerDocument.documentElement;
			if (parent === root || (name === 'bg' && isDrawing(element))) return true;
			if (!isDrawing(element)) return false;
			return ['p', 'txBody', 'xfrm', 'tr'].includes(name) || FORMAT.has(name) || SHAPES.has(name);
		},
		isList: (element) => LISTS.has(element.localName),
		isFixed: (child) => FIXED.has(child.localName),
		canSplit(versions) {
			if (versions[0]!.localName !== 'tbl') return true;
			// Rows of two versions fit into one table only while both have its columns.
			const grid = (table: Element) =>
				allElements(table)
					.filter(({ localName }) => localName === 'gridCol')
					.map((column) => column.getAttribute('w'))
					.join();
			return versions.every(
				(table) =>
					grid(table) === grid(versions[0]!) &&
					!allElements(table).some((node) => node.hasAttribute('vMerge')),
			);
		},
		isParagraph: (element) => element.localName === 'p' && namespace(element) === NS.a,
		whole,
		place(element) {
			const name = element.localName;
			const entry = NUMBERED[name];
			if (entry) return [{ kind: entry, number: numberIn(element) }];
			if (name === 'tblStyle')
				return [{ kind: 'style', name: element.getAttribute('styleName') ?? '' }];
			if (name === 'section' || name === 'custShow')
				return [{ kind: 'section', name: element.getAttribute('name') ?? '' }];
			if (name === 'cm' || name === 'cmAuthor' || name === 'author') {
				const steps = whole().filter(({ kind }) => kind === 'slide');
				return [...steps, { kind: 'comment', number: numberIn(element) }];
			}
			const steps = whole();
			const shape = shapeOf(element);
			if (!shape) {
				const isPart = !PARTS[/([A-Za-z]+)\d*\.xml$/u.exec(path)?.[1] ?? ''];
				return isPart || element === element.ownerDocument.documentElement || name === 'cSld'
					? steps
					: [...steps, { kind: 'settings', name }];
			}
			steps.push({ kind: 'shape', name: nameOf(shape) }, ...inTable(element));
			if (name === 'p') {
				const within =
					above(element, ({ localName }) => localName === 'txBody') ??
					(element.parentNode as Element);
				const paragraphs = allElements(within).filter(
					(node) => node.localName === 'p' && namespace(node) === NS.a,
				);
				steps.push({ kind: 'paragraph', number: paragraphs.indexOf(element) + 1 });
			} else if (name === 'txBody') steps.push({ kind: 'text' });
			else if (name === 'xfrm') steps.push({ kind: 'position' });
			else if (FORMAT.has(name)) steps.push({ kind: 'format' });
			return steps;
		},
		text(element) {
			if (namespace(element) === NS.p && element.localName === 'text')
				return element.textContent ?? '';
			if (namespace(element) !== NS.a) return undefined;
			if (element.localName === 't') return element.textContent ?? '';
			return element.localName === 'br' ? '\n' : undefined;
		},
		isObject: (element) =>
			namespace(element) === NS.p &&
			(element.localName === 'pic' || element.localName === 'graphicFrame'),
		describe: (attribute) => run.describe(logical, attribute),
	};
}

/** The shape that an animation or the end of a connector is for. */
const targetOf = (node: Element) =>
	(node.localName === 'spTgt'
		? node.getAttribute('spid')
		: node.localName === 'stCxn' || node.localName === 'endCxn'
			? node.getAttribute('id')
			: undefined) ?? undefined;
const shapeIds = (nodes: readonly Element[]) =>
	nodes.flatMap((node) => (node.localName === 'cNvPr' ? [node.getAttribute('id') ?? ''] : []));

/** Lets a shape change with what is animated or connected at it, so that removing it is noticed. */
export function markTargets(graph: PartGraph): void {
	for (const version of VERSIONS)
		for (const logical of graph.merged()) {
			const path = graph.path(version, logical);
			if (!path || !/^ppt\/slide/u.test(path)) continue;
			const nodes = allElements(graph.versions[version].doc(path).documentElement);
			const counts = new Map<string, number>();
			for (const node of nodes) {
				const id = targetOf(node);
				if (id) counts.set(id, (counts.get(id) ?? 0) + 1);
			}
			if (!counts.size) continue;
			for (const node of nodes) {
				const id = node.localName === 'cNvPr' ? node.getAttribute('id') : null;
				const count = id === null ? undefined : counts.get(id);
				// Pictures of a shape's own link are already named there.
				if (count && !node.hasAttribute(STATE)) node.setAttribute(STATE, `${MERGED}${count}`);
			}
		}
}

/** Frees the ends of connectors whose shape is gone, as PowerPoint does when it removes one. */
export function mendConnectors(root: Element): void {
	const nodes = allElements(root);
	const ids = new Set(shapeIds(nodes));
	for (const node of nodes) {
		const id = node.localName === 'spTgt' ? undefined : targetOf(node);
		if (id !== undefined && !ids.has(id)) node.parentNode!.removeChild(node);
	}
}

/** Two shapes with one id, an animation of a shape that is gone, a text without a paragraph. */
export function slideFaults(root: Element): string[] {
	const faults: string[] = [];
	const nodes = allElements(root);
	const ids = new Set<string>();
	for (const id of shapeIds(nodes)) {
		if (ids.has(id)) faults.push(`shape id ${id} is there twice`);
		ids.add(id);
	}
	for (const node of nodes) {
		if (node.localName === 'txBody' && !elements(node).some((child) => child.localName === 'p'))
			faults.push('a text body has no paragraph');
		const target = targetOf(node);
		if (target && !ids.has(target)) faults.push(`shape ${target} is missing`);
	}
	return faults;
}
