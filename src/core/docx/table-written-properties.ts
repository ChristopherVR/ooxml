// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Table, row and cell properties the model keeps only as written (each element's `w:` attributes
// by local name), so saving can restore them and a tracked property change can record them:
// table shading, cell spacing, caption and description; row alignment, cell spacing and hidden
// rows; fit-text cells.
import { orderChildren } from './element-order';
import {
	children,
	first,
	isElement,
	makeW,
	WORD_NS,
	type XmlDocument,
	type XmlElement,
} from './xml';

/** Elements of a properties element, each as its `w:` attributes by local name. */
export type WrittenProperties = Partial<Record<string, Record<string, string>>>;

/** `w:tblPr` children kept as written. */
export const TABLE_WRITTEN = ['shd', 'tblCellSpacing', 'tblCaption', 'tblDescription'] as const;
/** `w:trPr` children kept as written. */
export const ROW_WRITTEN = ['tblCellSpacing', 'jc', 'hidden'] as const;
/** `w:tcPr` children kept as written. */
export const CELL_WRITTEN = ['tcFitText'] as const;

/** The named children of `props` as written, or undefined when it has none of them. */
export function readWrittenProperties(
	props: XmlElement | undefined,
	names: readonly string[],
): WrittenProperties | undefined {
	if (!props) return undefined;
	const result: WrittenProperties = {};
	for (const child of Array.from(props.childNodes)) {
		if (!isElement(child) || child.namespaceURI !== WORD_NS) continue;
		const name = child.localName ?? '';
		if (!names.includes(name) || result[name]) continue;
		const attributes: Record<string, string> = {};
		for (const attribute of Array.from(child.attributes))
			if (attribute.namespaceURI === WORD_NS && attribute.localName)
				attributes[attribute.localName] = attribute.value;
		result[name] = attributes;
	}
	return Object.keys(result).length ? result : undefined;
}

const same = (a: unknown, b: unknown) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

function element(doc: XmlDocument, name: string, attributes: Record<string, string>): XmlElement {
	const created = makeW(doc, name);
	for (const [key, value] of Object.entries(attributes))
		created.setAttributeNS(WORD_NS, `w:${key}`, value);
	return created;
}

/**
 * Brings the named children of `owner`'s `local` properties element to `next` where they differ
 * from `base`, creating the properties element when needed and dropping it when left empty.
 */
export function patchWrittenProperties(
	doc: XmlDocument,
	owner: XmlElement,
	local: string,
	order: readonly string[],
	names: readonly string[],
	next: WrittenProperties | undefined,
	base: WrittenProperties | undefined,
): void {
	const changed = names.filter((name) => !same(next?.[name], base?.[name]));
	if (!changed.length) return;
	let props = first(owner, local);
	if (!props) {
		props = makeW(doc, local);
		owner.insertBefore(props, owner.firstChild);
	}
	for (const name of changed) {
		for (const old of children(props, name)) props.removeChild(old);
		const attributes = next?.[name];
		if (attributes) props.appendChild(element(doc, name, attributes));
	}
	orderChildren(props, order);
	if (!Array.from(props.childNodes).some(isElement) && !props.attributes.length)
		owner.removeChild(props);
}

/** Appends the written children of a new properties element. */
export function appendWrittenProperties(
	doc: XmlDocument,
	props: XmlElement,
	names: readonly string[],
	written: WrittenProperties | undefined,
): void {
	for (const name of names) {
		const attributes = written?.[name];
		if (attributes) props.appendChild(element(doc, name, attributes));
	}
}
