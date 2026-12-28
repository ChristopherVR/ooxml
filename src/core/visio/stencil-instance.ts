import { assertInstanceClipboardScope } from './edit-instance-clipboard';
import { dropReplacedParts, instanceSheet, rowKey, sectionKey } from './edit-instance-sheet';
import { groupScope, isGroupInstance, singleScope } from './edit-instance-scope';
import type { MasterTemplate } from './edit-text-instance';
import { remapSheetIds, unquotedVisioFormula } from './formula-source';
import { fail } from './package-common';
import { attribute, children } from './sheet';

const order = ['Cell', 'Trigger', 'Row', 'Section', 'Text', 'Data1', 'Data2', 'Data3'];
const parts = (node: Element) =>
	Array.from(node.childNodes).filter((item): item is Element => item.nodeType === 1);

function identity(node: Element): string {
	const kind = node.localName;
	if (!order.includes(kind))
		fail('UNSUPPORTED_EDIT_PACKAGE', `The selection has unsupported ${kind} markup.`);
	if (kind === 'Section') return `section:${sectionKey(node)}`;
	if (kind === 'Row') return `row:${rowKey(node)}`;
	return kind + ':' + (attribute(node, 'N') ?? '');
}

function attributes(base: Element, local: Element) {
	for (const attr of Array.from(local.attributes)) {
		if (attr.name === 'F' && attr.value === 'Inh') continue;
		if (attr.namespaceURI) base.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
		else base.setAttribute(attr.name, attr.value);
	}
}

/** Overlay local rows in place so geometry commands and text run indexes keep their order. */
function overlay(base: Element, local: Element, check: () => void) {
	attributes(base, local);
	const inherited = new Map(parts(base).map((node) => [identity(node), node]));
	for (const node of parts(local)) {
		check();
		if (node.localName === 'Shapes') continue;
		if (node.namespaceURI !== base.namespaceURI)
			fail('UNSUPPORTED_EDIT_PACKAGE', 'The shape uses an unsupported extension.');
		const previous = inherited.get(identity(node));
		const kind = node.localName;
		const deleted = ['true', '1'].includes(attribute(node, 'Del') ?? '');
		if (previous && !deleted && (kind === 'Section' || kind === 'Row')) {
			overlay(previous, node, check);
			continue;
		}
		if (previous && kind === 'Cell' && attribute(node, 'F') === 'Inh') {
			// A cache refreshed after a resize still takes the master's formula and unit.
			attributes(previous, node);
			continue;
		}
		const copy = base.ownerDocument!.importNode(node, true) as Element;
		if (previous) base.replaceChild(copy, previous);
		else {
			const ix = Number(attribute(node, 'IX'));
			const next = parts(base).find(
				(other) =>
					order.indexOf(other.localName) > order.indexOf(kind) ||
					(kind === 'Row' && other.localName === kind && Number(attribute(other, 'IX')) > ix),
			);
			base.insertBefore(copy, next ?? null);
		}
	}
}

/** Make a standalone master shape, with no link back to the drawing's Document Stencil. */
export async function standaloneInstance(
	local: Element,
	template: MasterTemplate,
	check: () => void,
) {
	const scope = isGroupInstance(local)
		? await groupScope(local, template)
		: singleScope(instanceSheet(local, await template(attribute(local, 'Master')!)));
	const mapping = new Map<string, string>();
	const ids = new Set<string>();
	for (const sheet of scope.sheets) {
		const id = attribute(sheet.instance, 'ID');
		const original = attribute(sheet.template, 'ID');
		if (
			!id ||
			!original ||
			mapping.has(original) ||
			ids.has(id) ||
			attribute(sheet.template, 'Type') === 'Foreign'
		)
			fail('UNSUPPORTED_EDIT_PACKAGE', 'The master has an ambiguous or embedded shape.');
		mapping.set(original, id);
		ids.add(id);
	}
	assertInstanceClipboardScope(scope.root.template, new Set(mapping.keys()));
	const copies = new Map<Element, Element>();
	const doc = local.ownerDocument!;
	for (const sheet of scope.sheets) {
		check();
		// The master's formulas use master IDs. Local overrides already use page IDs.
		const copy = doc.importNode(sheet.template, false) as Element;
		for (const node of parts(sheet.template))
			if (node.localName !== 'Shapes') copy.appendChild(doc.importNode(node, true));
		for (const node of Array.from(copy.getElementsByTagName('*'))) {
			const formula = attribute(node, 'F');
			if (formula) node.setAttribute('F', remapSheetIds(formula, mapping));
		}
		dropReplacedParts(sheet.instance, copy);
		overlay(copy, sheet.instance, check);
		for (const key of [
			'Master',
			'MasterShape',
			'UniqueID',
			'Name',
			'NameU',
			'IsCustomName',
			'IsCustomNameU',
		])
			copy.removeAttribute(key);
		copy.setAttribute('Type', isGroupInstance(sheet.instance) ? 'Group' : 'Shape');
		copies.set(sheet.instance, copy);
	}
	for (const sheet of scope.sheets) {
		const members = children(sheet.instance, 'Shapes').flatMap((group) => children(group, 'Shape'));
		const expected = children(sheet.template, 'Shapes').flatMap((group) =>
			children(group, 'Shape'),
		);
		const keys = new Set(members.map((node) => attribute(node, 'MasterShape')));
		if (
			expected.length !== members.length ||
			expected.some((node) => !keys.has(attribute(node, 'ID')))
		)
			fail('UNSUPPORTED_EDIT_PACKAGE', 'The selection does not include every master sub-shape.');
		if (!members.length) continue;
		const container = doc.createElementNS(local.namespaceURI, 'Shapes');
		for (const child of members) container.appendChild(copies.get(child)!);
		copies.get(sheet.instance)!.appendChild(container);
	}
	const shape = copies.get(local)!;
	for (const node of Array.from(shape.getElementsByTagName('*'))) {
		const formula = attribute(node, 'F');
		if (formula && /\b(?:Pages\s*\[|The(?:Page|Doc)\s*!)/i.test(unquotedVisioFormula(formula)))
			fail('UNSUPPORTED_EDIT_PACKAGE', 'The selected shape needs cells from the original drawing.');
	}
	return shape;
}
