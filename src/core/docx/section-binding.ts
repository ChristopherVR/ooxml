// A repeating section bound to custom XML shows one item per node its XPath selects, so an item
// added or deleted in the document adds or removes a node. Word 16 was measured for the form: the
// new node is an empty copy of the one beside it (same elements and attributes, no values), and the
// XPaths in the items after it are renumbered. The node of an item that was moved goes with it (what
// Word does then was not measured). A section whose nodes cannot be told by its items
// is refused, so the data and the content never disagree in a saved document.
import type JSZip from 'jszip';
import type { ContentControl } from './content-control-model';
import { chainOf } from './content-controls/chains';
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

interface Controlled {
	contentControl?: ContentControl | undefined;
	outerContentControls?: ContentControl[] | undefined;
}
/**
 * The blocks of a story, by their controls alone: the package's own types meet its published ones
 * at this module, and the units in a whole block are other types in each.
 */
export interface ControlledBlock extends Controlled {
	rows?: readonly (readonly {
		paragraphs: readonly ControlledBlock[];
		sourceBlocks?: readonly ControlledBlock[] | undefined;
	}[])[];
	rowProperties?: readonly Controlled[] | undefined;
}

/** The ids of the items in `blocks`, in order, once for each run of blocks, rows or text they hold. */
function itemOrder(blocks: readonly ControlledBlock[]): {
	ids: string[];
	of: Map<string, Set<string>>;
} {
	const ids: string[] = [];
	const of = new Map<string, Set<string>>();
	/** Items open at each depth, so that a nested section's items do not end the one around them. */
	let open: string[] = [];
	const visit = (holder: Controlled | undefined, around: readonly ContentControl[]) => {
		const chain = [...around, ...chainOf(holder as Parameters<typeof chainOf>[0])];
		const items: string[] = [];
		chain.forEach(({ id, kind }, index) => {
			if (kind !== 'repeatingSectionItem') return;
			if (open[items.length] !== id) {
				ids.push(id);
				open = open.slice(0, items.length);
			}
			items.push(id);
			const section = chain[index - 1];
			if (section?.kind !== 'repeatingSection') return;
			of.set(section.id, (of.get(section.id) ?? new Set()).add(id));
		});
		open = items;
		return chain;
	};
	const walk = (list: readonly ControlledBlock[], around: readonly ContentControl[]) => {
		for (const block of list) {
			const chain = visit(block, around);
			block.rows?.forEach((row, index) => {
				const inRow = visit(block.rowProperties?.[index], chain);
				for (const cell of row) walk(cell.sourceBlocks ?? cell.paragraphs, inRow);
			});
		}
	};
	walk(blocks, []);
	return { ids, of };
}

/**
 * Whether the items of `section` are the ones the model has, in its order, and none is inside
 * another or there twice.
 */
function agrees({ element, items }: BoundSection, model: ReturnType<typeof itemOrder>): boolean {
	const now = items.map((item) => item.id);
	const direct = new Set(items.map((item) => item.element));
	for (const control of controlsOf(element)) {
		if (kindOf(control) !== 'repeatingSectionItem' || direct.has(control)) continue;
		let parent = control.parentNode as XmlElement;
		while (parent !== element && !(isSdt(parent) && kindOf(parent) === 'repeatingSection'))
			parent = parent.parentNode as XmlElement;
		if (parent === element) return false;
	}
	const written = new Set(now);
	const expected = model.ids.filter((id) => written.has(id));
	const known = new Set(expected);
	return (
		written.size === now.length &&
		[...(model.of.get(idOf(element)!) ?? [])].every((id) => written.has(id)) &&
		expected.join() === now.filter((id) => known.has(id!)).join()
	);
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
 * anew. A section whose items are the ones it had is not touched. Refused, before any node changes,
 * when the written items are not those of `blocks`, the model's.
 */
export async function syncBoundSections(
	zip: JSZip,
	mainPart: string,
	sourceXml: string,
	blocks: readonly ControlledBlock[],
	sourceBlocks: readonly ControlledBlock[],
): Promise<void> {
	const source = boundSections(parseXml(sourceXml));
	if (!source.size) return;
	const document = parseXml(await zip.file(mainPart)!.async('string'));
	const parts = new Map<string, XmlDocument>();
	const [model, sourceModel] = [itemOrder(blocks), itemOrder(sourceBlocks)];
	let otherStories: XmlElement[] | undefined;
	let changed = false;
	for (const [id, section] of boundSections(document)) {
		const before = source.get(id);
		if (!before) continue;
		const was = before.items.map((item) => item.id);
		const now = section.items.map((item) => item.id);
		const sound = agrees(section, model);
		// A document that came with items inside one another keeps them until they are edited.
		if (was.join() === now.join() && (sound || !agrees(before, sourceModel))) continue;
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
		if (!sound) return refuse(id, 'an item is split, or its content was moved into another item');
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
		const [template] = selected.nodes;
		if (!template) return refuse(id, 'it has no node to copy');
		const { parent } = selected;
		let previous: XmlElement | undefined;
		const anchor = template.ownerDocument.createComment('');
		parent.insertBefore(anchor, template);
		// The nodes of the items that stay take one another's places in the new order.
		const places = selected.nodes
			.filter((_, index) => kept.includes(was[index]))
			.map((node) => {
				const place = node.ownerDocument.createComment('');
				parent.replaceChild(place, node);
				return place;
			});
		places.forEach((place, index) => parent.replaceChild(nodeOf.get(kept[index]!)!, place));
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
