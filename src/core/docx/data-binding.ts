// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Data-bound content controls (`w:dataBinding`): Word shows the value of the custom XML node the
// binding's XPath selects, not the text in the document, so an edit of the control's text must be
// written to that node as well. Supported XPath: an absolute path of child steps (`/a/b`,
// `/ns0:a/ns0:b[2]`), optionally ending in an attribute (`/@id`) or `text()`. Anything else is
// refused with a diagnostic, since writing a guessed node would show a wrong value in Word.
import type JSZip from 'jszip';
import type { Block, DocumentModel, Paragraph } from './model';
import { buildXml, elements, first, getW, parseXml, WORD_NS } from './xml';
import type { XmlElement } from './xml';
import { bindingOf, parseXPath, type Binding, type Step } from './binding-path';
import { cellSourceBlocks } from './cell-blocks';
import type { ContentControl } from './content-control-model';
import {
	ensureContentTypeOverride,
	ensureRelationship,
	PROPERTY_CONTENT_TYPES,
	PROPERTY_PART_NAMES,
	RELATIONSHIP_TYPES,
} from '../opc/index';
import { CORE_PROPERTIES_STORE, EXTENDED_PROPERTIES_STORE } from './quick-parts';

/** Bindings of the source document's controls, by control id (`w:dataBinding`, `w15:dataBinding`). */
function sourceBindings(sourceXml: string): Map<string, Binding> {
	const result = new Map<string, Binding>();
	const document = parseXml(sourceXml);
	for (const sdt of Array.from(document.getElementsByTagNameNS(WORD_NS, 'sdt'))) {
		const sdtPr = first(sdt, 'sdtPr');
		const id = getW(first(sdtPr, 'id'), 'val');
		const binding = bindingOf(sdtPr);
		if (id && binding) result.set(id, binding);
	}
	return result;
}

/**
 * The text of each data-bound control of the body, by id; a control around several paragraphs joins
 * them by newline. A control that shows its placeholder holds no value. The check boxes that are
 * clear are put in `cleared`.
 */
function boundTexts(model: DocumentModel, cleared?: Set<string>): Map<string, string> {
	const parts = new Map<string, string[]>();
	const add = (id: string, text: string) => parts.set(id, [...(parts.get(id) ?? []), text]);
	const bound = (control: ContentControl | undefined): control is ContentControl => {
		if (!control?.dataBound) return false;
		if (control.kind === 'checkbox' && !control.checked) cleared?.add(control.id);
		return true;
	};
	const textOf = (control: ContentControl, paragraph: Paragraph) =>
		control.showingPlaceholder ? '' : paragraph.runs.map((run) => run.text).join('');
	const visit = (blocks: readonly Block[]): void => {
		for (const block of blocks) {
			if (block.type === 'paragraph') {
				const own = block.contentControl;
				if (bound(own)) {
					add(own.id, textOf(own, block));
					continue;
				}
				const inline = new Map<string, string>();
				for (const run of block.runs) {
					const control = run.contentControl;
					if (!bound(control)) continue;
					if (!inline.has(control.id)) inline.set(control.id, '');
					if (!control.showingPlaceholder)
						inline.set(control.id, inline.get(control.id)! + run.text);
				}
				for (const [id, text] of inline) add(id, text);
				continue;
			}
			for (const cell of block.rows.flat()) {
				const control = cell.contentControl;
				if (bound(control))
					for (const paragraph of cell.paragraphs) add(control.id, textOf(control, paragraph));
				else visit(cellSourceBlocks(cell));
			}
		}
	};
	visit(model.blocks);
	return new Map([...parts].map(([id, texts]) => [id, texts.join('\n')]));
}

const matches = (element: XmlElement, step: Step, binding: Binding): boolean =>
	element.localName === step.name &&
	(element.namespaceURI ?? '') === (step.prefix ? (binding.prefixes.get(step.prefix) ?? '') : '');

/** The elements `step` names in `parent`; the root itself without one. */
export const stepInto = (
	parent: XmlElement | undefined,
	root: XmlElement,
	step: Step,
	binding: Binding,
): XmlElement[] => (parent ? elements(parent) : [root]).filter((e) => matches(e, step, binding));

/**
 * Sets the text of the node `binding` selects in `root`; false when the path selects nothing.
 * `create` adds the last element of the path when it is missing (the property parts list only the
 * properties that are set).
 */
function writeValue(
	root: XmlElement,
	binding: Binding,
	value: string,
	create = false,
): boolean | 'unsupported' {
	const path = parseXPath(binding);
	if (!path) return 'unsupported';
	let node: XmlElement | undefined = root;
	for (const [depth, step] of path.steps.entries()) {
		const candidates = stepInto(depth ? node : undefined, root, step, binding);
		const parent: XmlElement | undefined = node;
		node = candidates[step.index - 1];
		if (!node && create && parent && depth === path.steps.length - 1 && !path.attribute) {
			if (!value) return true;
			const ns = step.prefix ? binding.prefixes.get(step.prefix) : undefined;
			// Reuse the parent's own prefix (or default namespace) when it shares the namespace.
			const known: string | null = ns
				? parent.namespaceURI === ns
					? parent.prefix
					: parent.lookupPrefix(ns)
				: null;
			node = !ns
				? parent.ownerDocument.createElement(step.name)
				: known || parent.namespaceURI === ns
					? parent.ownerDocument.createElementNS(ns, known ? `${known}:${step.name}` : step.name)
					: parent.ownerDocument.createElementNS(ns, `${step.prefix}:${step.name}`);
			parent.appendChild(node);
		}
		if (!node) return false;
	}
	if (path.attribute) {
		const { prefix, name } = path.attribute;
		const ns = prefix ? binding.prefixes.get(prefix) : undefined;
		if (ns) node!.setAttributeNS(ns, `${prefix}:${name}`, value);
		else node!.setAttribute(name, value);
		return true;
	}
	for (const child of Array.from(node!.childNodes)) node!.removeChild(child);
	if (value) node!.appendChild(node!.ownerDocument.createTextNode(value));
	return true;
}

/** The custom XML item part whose `ds:itemID` is `storeItemId`, if the package has one. */
export async function findItemPart(zip: JSZip, storeItemId: string): Promise<string | undefined> {
	const wanted = storeItemId.toLowerCase();
	// Word's built-in stores: the document's own property parts.
	if (wanted === CORE_PROPERTIES_STORE.toLowerCase()) return PROPERTY_PART_NAMES.core;
	if (wanted === EXTENDED_PROPERTIES_STORE.toLowerCase()) return PROPERTY_PART_NAMES.app;
	for (const name of Object.keys(zip.files)) {
		const props = /^customXml\/itemProps(\d+)\.xml$/.exec(name);
		if (!props) continue;
		const root = parseXml(await zip.file(name)!.async('string')).documentElement;
		const id = Array.from(root.attributes).find((attribute) => attribute.localName === 'itemID');
		if ((id?.value ?? '').toLowerCase() === wanted) return `customXml/item${props[1]}.xml`;
	}
	return undefined;
}

/**
 * Writes the changed text of data-bound controls to their custom XML parts. A control whose store
 * part the package does not hold is left alone (there is no value to keep in step); an XPath
 * outside the supported forms, or one that selects no node, throws.
 */
export async function applyDataBindings(
	zip: JSZip,
	model: DocumentModel,
	base: DocumentModel,
	readDocument: () => Promise<string>,
): Promise<void> {
	// The node of a new item is empty, and so are its controls: a clear check box has no value yet.
	const cleared = new Set<string>();
	const now = boundTexts(model, cleared);
	// The document part is only read when the body holds a bound control.
	if (!now.size) return;
	const documentXml = await readDocument();
	const before = boundTexts(base);
	const bindings = sourceBindings(documentXml);
	// A control that a new item copied still shows what its node held when the document was opened:
	// that is no edit, and must not undo one made in another control that shows the same node.
	const nodeKey = ({ storeItemId, xpath }: Binding) => `${storeItemId.toLowerCase()} ${xpath}`;
	const shown = new Set<string>();
	for (const [id, text] of before) {
		const binding = bindings.get(id);
		if (binding) shown.add(`${nodeKey(binding)} ${text}`);
	}
	const parsed = new Map<string, ReturnType<typeof parseXml>>();
	for (const [id, text] of now) {
		const binding = bindings.get(id);
		if (!binding || before.get(id) === text) continue;
		if (!before.has(id) && (cleared.has(id) || shown.has(`${nodeKey(binding)} ${text}`))) continue;
		const part = await findItemPart(zip, binding.storeItemId);
		if (!part) continue;
		const file = zip.file(part);
		if (!file && !part.startsWith('docProps/')) continue;
		const document =
			parsed.get(part) ?? parseXml(file ? await file.async('string') : emptyPart(part));
		parsed.set(part, document);
		const written = writeValue(
			document.documentElement,
			binding,
			text,
			part.startsWith('docProps/'),
		);
		if (written !== true)
			throw new Error(
				written === 'unsupported'
					? `Cannot update the data-bound content control ${id}: the XPath ${binding.xpath} is not supported, so Word would keep showing the old bound value. The original DOCX package remains unchanged.`
					: `Cannot update the data-bound content control ${id}: the XPath ${binding.xpath} selects no node in ${part}. The original DOCX package remains unchanged.`,
			);
	}
	for (const [part, document] of parsed) {
		const existed = Boolean(zip.file(part));
		zip.file(part, buildXml(document));
		if (!existed) await registerPropertyPart(zip, part);
	}
}

/** The empty core or extended properties part a bound control's first value is written into. */
function emptyPart(part: string): string {
	const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
	return part === PROPERTY_PART_NAMES.core
		? `${header}<cp:coreProperties xmlns:cp="${CP}" xmlns:dc="${DC}"/>`
		: `${header}<Properties xmlns="${EP}"/>`;
}

async function registerPropertyPart(zip: JSZip, part: string): Promise<void> {
	const core = part === PROPERTY_PART_NAMES.core;
	await ensureContentTypeOverride(
		zip,
		part,
		core ? PROPERTY_CONTENT_TYPES.core : PROPERTY_CONTENT_TYPES.app,
	);
	await ensureRelationship(
		zip,
		'_rels/.rels',
		core ? RELATIONSHIP_TYPES.coreProperties : RELATIONSHIP_TYPES.extendedProperties,
		part,
	);
}

const CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const DC = 'http://purl.org/dc/elements/1.1/';
const EP = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
