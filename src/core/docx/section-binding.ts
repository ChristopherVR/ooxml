// A repeating section bound to custom XML shows one item per node its XPath selects, so an item
// added or deleted in the document adds or removes a node. Word 16 was measured for the form: the
// new node is an empty copy of the one beside it (same elements and attributes, no values), and the
// XPaths in the items after it are renumbered. A section whose nodes cannot be told by its items
// is refused, so the data and the content never disagree in a saved document.
import type JSZip from 'jszip';
import { bindingElement, bindingOf, type Binding, type BindingPath } from './binding-path';
import { isSdt, parseKind, sdtContent } from './content-control';
import { findItemPart, stepInto } from './data-binding';
import {
	buildXml,
	elements,
	first,
	getW,
	importElement,
	isElement,
	parseXml,
	WORD_NS,
} from './xml';
import type { XmlDocument, XmlElement } from './xml';
import { nodeWithin, sectionPath, xpathInNode } from './section-path';

export interface BoundSection {
	element: XmlElement;
	binding: Binding;
	/** The section's item elements and the id of each (undefined without `w:id`). */
	items: { element: XmlElement; id: string | undefined }[];
}

const idOf = (sdt: XmlElement) => getW(first(first(sdt, 'sdtPr'), 'id'), 'val');
const kindOf = (sdt: XmlElement) => {
	const sdtPr = first(sdt, 'sdtPr');
	return sdtPr && parseKind(sdtPr);
};

const refuse = (id: string, reason: string): never => {
	throw new Error(
		`Cannot add or delete items of the data-bound repeating section ${id}: ${reason}. Undo the change to its items to save. The original DOCX package remains unchanged.`,
	);
};

const controlsOf = (root: XmlDocument | XmlElement): XmlElement[] =>
	Array.from(root.getElementsByTagNameNS(WORD_NS, 'sdt'));

/** The controls of the headers, footers and notes that are bound. */
async function storyControls(zip: JSZip): Promise<XmlElement[]> {
	const found: XmlElement[] = [];
	for (const name of Object.keys(zip.files)) {
		if (!/^word\/(?:header|footer|footnotes|endnotes)\d*\.xml$/.test(name)) continue;
		const xml = await zip.file(name)!.async('string');
		if (xml.includes('dataBinding')) found.push(...controlsOf(parseXml(xml)));
	}
	return found;
}

/** The bound repeating sections of a part, by control id. */
export function boundSections(document: XmlDocument): Map<string, BoundSection> {
	const found = new Map<string, BoundSection>();
	for (const element of controlsOf(document)) {
		if (kindOf(element) !== 'repeatingSection') continue;
		const id = idOf(element);
		const binding = bindingOf(first(element, 'sdtPr'));
		const content = sdtContent(element);
		if (!id || !binding || !content) continue;
		const items = elements(content)
			.filter((child) => isSdt(child) && kindOf(child) === 'repeatingSectionItem')
			.map((child) => ({ element: child, id: idOf(child) }));
		found.set(id, { element, binding, items });
	}
	return found;
}

/** The nodes a section repeats, and the element that holds them. */
export function sectionNodes(root: XmlElement, binding: Binding, path: BindingPath) {
	let parent: XmlElement | undefined;
	for (const [depth, step] of path.steps.slice(0, -1).entries())
		parent = stepInto(depth ? parent : undefined, root, step, binding)[step.index - 1];
	const last = path.steps.at(-1)!;
	return parent && { parent, nodes: stepInto(parent, root, last, binding) };
}

const XSI_NS = 'http://www.w3.org/2001/XMLSchema-instance';

/**
 * Whether a node or one in it has an `xsi:type` or `xsi:nil`: neither has an empty value, and Word
 * adds no item to such a section ("Another person cannot be added to the document.").
 */
export const hasSchemaValues = (node: XmlElement): boolean =>
	[node, ...Array.from(node.getElementsByTagName('*'))].some(
		(element) => element.hasAttributeNS(XSI_NS, 'type') || element.hasAttributeNS(XSI_NS, 'nil'),
	);

/** An empty copy of a node: its elements and attributes without their values. */
function emptyCopy(node: XmlElement): XmlElement {
	const copy = importElement(node.ownerDocument, node);
	const empty = (element: XmlElement) => {
		for (const attribute of Array.from(element.attributes))
			if (attribute.name !== 'xmlns' && attribute.prefix !== 'xmlns') attribute.value = '';
		for (const child of Array.from(element.childNodes))
			if (isElement(child)) empty(child);
			else element.removeChild(child);
	};
	empty(copy);
	return copy;
}

/** Renumbers the bindings in `item` to the section's node `index`. */
function renumber(item: XmlElement, section: BoundSection, path: BindingPath, index: number) {
	const id = idOf(section.element)!;
	for (const sdt of [item, ...controlsOf(item)]) {
		const element = bindingElement(first(sdt, 'sdtPr'));
		const binding = bindingOf(first(sdt, 'sdtPr'));
		if (!element || !binding) continue;
		const within = nodeWithin(section.binding, path, binding);
		if (within === undefined) continue;
		if (within === 'unknown') return refuse(id, `the XPath ${binding.xpath} is not supported`);
		if (kindOf(sdt) === 'repeatingSection')
			return refuse(id, 'another bound repeating section is inside its items');
		if (within !== index)
			element.setAttributeNS(WORD_NS, 'w:xpath', xpathInNode(binding.xpath, path, index));
	}
}

/**
 * Brings the custom XML of the bound repeating sections in step with the items the written main
 * part holds, compared with those of the source document, and numbers the bindings in the items
 * anew. A section whose items are the ones it had is not touched.
 */
export async function syncBoundSections(
	zip: JSZip,
	mainPart: string,
	sourceXml: string,
): Promise<void> {
	const source = boundSections(parseXml(sourceXml));
	if (!source.size) return;
	const document = parseXml(await zip.file(mainPart)!.async('string'));
	const parts = new Map<string, XmlDocument>();
	let otherStories: XmlElement[] | undefined;
	let changed = false;
	for (const [id, section] of boundSections(document)) {
		const before = source.get(id);
		if (!before) continue;
		const was = before.items.map((item) => item.id);
		const now = section.items.map((item) => item.id);
		if (was.length === now.length && was.every((item, index) => item === now[index])) continue;
		const part = await findItemPart(zip, section.binding.storeItemId);
		const file = part ? zip.file(part) : undefined;
		// Without the data there is nothing to disagree with.
		if (!part || !file) continue;
		const path = sectionPath(section.binding);
		if (!path) return refuse(id, `the XPath ${section.binding.xpath} is not supported`);
		const data = parts.get(part) ?? parseXml(await file.async('string'));
		parts.set(part, data);
		const selected = sectionNodes(data.documentElement, section.binding, path);
		if (!selected || selected.nodes.length !== was.length)
			return refuse(
				id,
				`it has ${was.length} items for ${selected?.nodes.length ?? 0} nodes of ${part}`,
			);
		if ([...was, ...now].some((item) => !item) || new Set(was).size !== was.length)
			return refuse(id, 'its items have no ids of their own');
		const inside = new Set(controlsOf(section.element));
		const outside = [...controlsOf(document), ...(otherStories ??= await storyControls(zip))];
		for (const sdt of outside) {
			const binding = inside.has(sdt) ? undefined : bindingOf(first(sdt, 'sdtPr'));
			if (sdt !== section.element && binding && nodeWithin(section.binding, path, binding))
				return refuse(id, 'a control outside it shows the same data');
		}
		const nodeOf = new Map(was.map((item, index) => [item!, selected.nodes[index]!]));
		const kept = now.filter((item) => nodeOf.has(item!));
		if (kept.some((item, index) => index > 0 && was.indexOf(item) < was.indexOf(kept[index - 1])))
			return refuse(id, 'its items changed their order');
		const [template] = selected.nodes;
		if (!template) return refuse(id, 'it has no node to copy');
		const { parent } = selected;
		let previous: XmlElement | undefined;
		const anchor = template.ownerDocument.createComment('');
		parent.insertBefore(anchor, template);
		for (const [index, item] of section.items.entries()) {
			let node = nodeOf.get(item.id!);
			if (!node) {
				const beside = previous ?? template;
				if (hasSchemaValues(beside)) return refuse(id, 'its nodes have an xsi:type or xsi:nil');
				node = emptyCopy(beside);
				parent.insertBefore(node, previous ? previous.nextSibling : anchor);
			}
			previous = node;
			renumber(item.element, section, path, index + 1);
		}
		parent.removeChild(anchor);
		const present = new Set(now);
		for (const [item, node] of nodeOf) if (!present.has(item)) parent.removeChild(node);
		changed = true;
	}
	if (!changed) return;
	zip.file(mainPart, buildXml(document));
	for (const [part, data] of parts) zip.file(part, buildXml(data));
}
