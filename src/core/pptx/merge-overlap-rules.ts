// What a choice between two versions of a presentation can be made for, how each place is called,
// and what must still be there once the choices are made.
import type JSZip from 'jszip';
import type { PartFaults } from '../opc/merge-references';
import { parseRelationships, resolvePartPath } from '../opc/relationships';
import { describePlace, type MergeOverlap, type MergeOverlapStep } from '../text/merge-overlap';
import { decodeXmlPartText } from '../xml/decode';
import type { OverlapRules } from '../xml/merge-overlaps';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { elements, parseXml } from '../xml/xml';

const namespace = (node: Element) => normalizeNamespaceUri(node.namespaceURI ?? '');
const isDrawing = (node: Element) => namespace(node) === NS.a || namespace(node) === NS.p;
const SHAPES = new Set(['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp']);
const FORMAT = new Set(['spPr', 'grpSpPr', 'bodyPr', 'tcPr']);
const all = (root: Element) => [root, ...Array.from(root.getElementsByTagName('*'))];

const shapeOf = (node: Element): Element | undefined => {
	for (let up: Node | null = node; up?.nodeType === 1; up = up.parentNode)
		if (SHAPES.has((up as Element).localName) && namespace(up as Element) === NS.p)
			return up as Element;
	return undefined;
};
const nameOf = (shape: Element) => {
	const own = all(shape).find((node) => node.localName === 'cNvPr');
	return own?.getAttribute('name') || own?.getAttribute('id') || '';
};

const PARTS: Readonly<Record<string, MergeOverlapStep['kind']>> = {
	slide: 'slide',
	notesSlide: 'notes',
	slideLayout: 'layout',
	slideMaster: 'master',
	notesMaster: 'master',
	handoutMaster: 'master',
};

export function slideOverlapRules(path: string): OverlapRules {
	return {
		unit(element) {
			if (!isDrawing(element)) return undefined;
			const name = element.localName;
			if (name === 'graphicFrame' || name === 'grpSp') return 'presence';
			return name === 'p' ||
				name === 'txBody' ||
				name === 'xfrm' ||
				FORMAT.has(name) ||
				SHAPES.has(name)
				? 'whole'
				: undefined;
		},
		place(element) {
			const [, part = '', number] = /([A-Za-z]+)(\d+)\.xml$/u.exec(path) ?? [];
			const steps: MergeOverlapStep[] = [{ kind: PARTS[part] ?? 'slide', number: Number(number) }];
			const shape = shapeOf(element);
			if (shape) steps.push({ kind: 'shape', name: nameOf(shape) });
			const name = element.localName;
			if (name === 'p' && shape) {
				const paragraphs = all(shape).filter(
					(node) => node.localName === 'p' && namespace(node) === NS.a,
				);
				steps.push({ kind: 'paragraph', number: paragraphs.indexOf(element) + 1 });
			} else if (name === 'txBody') steps.push({ kind: 'text' });
			else if (name === 'xfrm') steps.push({ kind: 'position' });
			else if (FORMAT.has(name)) steps.push({ kind: 'format' });
			return steps;
		},
		text(element) {
			if (namespace(element) !== NS.a) return undefined;
			if (element.localName === 't') return element.textContent ?? '';
			return element.localName === 'br' ? '\n' : undefined;
		},
		isObject: (element) =>
			namespace(element) === NS.p &&
			(element.localName === 'pic' || element.localName === 'graphicFrame'),
	};
}

/** Two shapes with one id, an animation or connector of a shape that is gone, a text without one. */
export const slidePartFaults: PartFaults = (root) => {
	const faults: string[] = [];
	const nodes = all(root);
	const ids = new Set<string>();
	for (const node of nodes) {
		if (node.localName !== 'cNvPr') continue;
		const id = node.getAttribute('id') ?? '';
		if (ids.has(id)) faults.push(`shape id ${id} is there twice`);
		ids.add(id);
	}
	for (const node of nodes) {
		if (node.localName === 'txBody' && !elements(node).some((child) => child.localName === 'p'))
			faults.push('a text body has no paragraph');
		const target =
			node.localName === 'spTgt'
				? node.getAttribute('spid')
				: node.localName === 'stCxn' || node.localName === 'endCxn'
					? node.getAttribute('id')
					: undefined;
		if (target && !ids.has(target)) faults.push(`shape ${target} is missing`);
	}
	return faults;
};

/** The place of each slide in the show, by its part; the numbers in part names are not that. */
async function slideNumbers(zip: JSZip): Promise<Map<string, number>> {
	const read = async (path: string) => {
		const bytes = await zip.file(path)?.async('uint8array');
		return bytes && decodeXmlPartText(bytes, true);
	};
	const main = 'ppt/presentation.xml';
	const [source, rels] = [await read(main), await read('ppt/_rels/presentation.xml.rels')];
	const numbers = new Map<string, number>();
	if (!source || !rels) return numbers;
	const targets = parseRelationships(rels);
	for (const node of all(parseXml(source).documentElement)) {
		if (node.localName !== 'sldId') continue;
		const id = Array.from(node.attributes).find(
			(attribute) => normalizeNamespaceUri(attribute.namespaceURI ?? '') === NS.r,
		)?.value;
		const target = id && targets.get(id)?.target;
		if (target) numbers.set(resolvePartPath(main, target), numbers.size + 1);
	}
	for (const [path, number] of [...numbers]) {
		const own = await read(path.replace(/([^/]+)$/u, '_rels/$1.rels'));
		for (const relation of parseRelationships(own).values())
			if (relation.type.endsWith('/notesSlide'))
				numbers.set(resolvePartPath(path, relation.target), number);
	}
	return numbers;
}

/** The overlaps with the numbers that the slides have in the presentation. */
export async function numberSlides(
	overlaps: readonly MergeOverlap[],
	zip: JSZip,
): Promise<MergeOverlap[]> {
	const numbers = await slideNumbers(zip);
	return overlaps.map((overlap) => {
		const number = numbers.get(overlap.part);
		const [first, ...rest] = overlap.place;
		if (number === undefined || !first) return overlap;
		const place = [{ ...first, number }, ...rest];
		return { ...overlap, place, where: describePlace(place) };
	});
}
