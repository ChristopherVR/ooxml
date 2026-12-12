import { elements, first, isElement } from '../../xml/index';
import { element } from '../create-document';
import { fail } from '../package-common';

/** DatadiagramML uses the parent element for a group of cells or one indexed row.
 * Only the vocabulary of the drawing is interpreted. SolutionXML is opaque. */
const groups = new Set([
	'XForm',
	'XForm1D',
	'Line',
	'Fill',
	'LayerMem',
	'StyleProp',
	'Foreign',
	'PageProps',
	'TextBlock',
	'TextXForm',
	'Align',
	'Protection',
	'Help',
	'Misc',
	'RulerGrid',
	'DocProps',
	'Image',
	'Group',
	'Layout',
	'PageLayout',
	'PrintProps',
]);
const sections = new Map([
	['Char', 'Character'],
	['Para', 'Paragraph'],
	['Tabs', 'Tabs'],
	['Scratch', 'Scratch'],
	['Connection', 'Connection'],
	['ConnectionABCD', 'Connection'],
	['Field', 'Field'],
	['Control', 'Controls'],
	['Layer', 'Layer'],
	['User', 'User'],
	['Prop', 'Property'],
	['Hyperlink', 'Hyperlink'],
	['Reviewer', 'Reviewer'],
	['Annotation', 'Annotation'],
]);
const geometryRows = new Set([
	'MoveTo',
	'LineTo',
	'ArcTo',
	'InfiniteLine',
	'Ellipse',
	'EllipticalArcTo',
	'SplineStart',
	'SplineKnot',
	'PolylineTo',
	'NURBSTo',
	'RelMoveTo',
	'RelLineTo',
	'RelCubBezTo',
	'RelQuadBezTo',
	'RelEllipticalArcTo',
]);

export function parts(source: Element): Element[] {
	return elements(source).filter((child) => child.namespaceURI === source.namespaceURI);
}

export function part(source: Element, name: string): Element | undefined {
	return first(source, name, source.namespaceURI!, false);
}

function copy(source: Element, target: Element, name: string, as = name): void {
	const value = source.getAttribute(name);
	if (value !== null) target.setAttribute(as, value);
}

export function header(parent: Element, source: Element, name = source.localName): Element {
	const target = element(parent, name);
	for (const attr of source.attributes) {
		if (!attr.namespaceURI && !attr.name.includes(':') && attr.name !== 'xmlns')
			target.setAttribute(attr.name, attr.value);
	}
	return target;
}

function cell(parent: Element, source: Element, name = source.localName): void {
	const target = element(parent, 'Cell', { N: name });
	copy(source, target, 'F');
	copy(source, target, 'Unit', 'U');
	copy(source, target, 'Err', 'E');
	const value = source.textContent ?? '';
	if (value || source.getAttribute('F') !== 'Inh') target.setAttribute('V', value);
}

function geometry(parent: Element, source: Element, index: number): void {
	const section = element(parent, 'Section', {
		N: 'Geometry',
		IX: source.getAttribute('IX') ?? String(index),
	});
	copy(source, section, 'Del');
	let next = 1;
	for (const item of parts(source)) {
		if (!geometryRows.has(item.localName)) {
			if (['NoFill', 'NoLine', 'NoShow', 'NoSnap', 'NoQuickDrag'].includes(item.localName))
				cell(section, item);
			continue;
		}
		const row = element(section, 'Row', {
			T: item.localName,
			IX: item.getAttribute('IX') ?? String(next),
		});
		next++;
		copy(item, row, 'Del');
		for (const value of parts(item)) cell(row, value);
	}
}

function rowCells(row: Element, item: Element): void {
	copy(item, row, 'Del');
	const name = item.getAttribute('NameU') ?? item.getAttribute('Name');
	if (name) row.setAttribute('N', name);
	let index = 0;
	for (const value of parts(item)) {
		if (item.localName === 'Tabs' && value.localName === 'Tab') {
			const suffix = value.getAttribute('IX') ?? String(index++);
			if (suffix.length > 16) fail('INVALID_VDX', 'Invalid tab stop index.');
			for (const tab of parts(value)) cell(row, tab, tab.localName + suffix);
		} else cell(row, value);
	}
}

export function sheet(parent: Element, source: Element): void {
	const rows = new Map<string, { section: Element; count: number }>();
	let geometryIndex = 0;
	for (const item of parts(source)) {
		const kind = item.localName;
		if (groups.has(kind)) {
			for (const value of parts(item)) cell(parent, value);
		} else if (kind === 'Geom') geometry(parent, item, geometryIndex++);
		else {
			const name = sections.get(kind);
			if (!name) continue;
			let group = rows.get(name);
			if (!group) {
				group = { section: element(parent, 'Section', { N: name }), count: 0 };
				rows.set(name, group);
			}
			const row = element(group.section, 'Row');
			if (item.hasAttribute('IX')) copy(item, row, 'IX');
			else if (!item.hasAttribute('NameU') && !item.hasAttribute('Name'))
				row.setAttribute('IX', String(group.count));
			group.count++;
			rowCells(row, item);
		}
	}
}

function text(parent: Element, source: Element): void {
	const target = element(parent, 'Text');
	for (const node of source.childNodes) {
		if (node.nodeType === 3 || node.nodeType === 4)
			target.appendChild(target.ownerDocument!.createTextNode(node.nodeValue ?? ''));
		else if (
			isElement(node) &&
			node.namespaceURI === source.namespaceURI &&
			['cp', 'pp', 'tp', 'fld'].includes(node.localName)
		) {
			const marker = header(target, node);
			if (node.localName === 'fld') marker.textContent = node.textContent;
		}
	}
}

export interface PreviewContext {
	check: () => void;
	shapesLeft: number;
	maxDepth: number;
	picture: (parent: Element, data: Element) => void;
}

export function contents(parent: Element, source: Element, ctx: PreviewContext, depth = 1): void {
	const shapes = part(source, 'Shapes');
	if (shapes) {
		const container = element(parent, 'Shapes');
		for (const shape of parts(shapes)) {
			if (shape.localName !== 'Shape') continue;
			ctx.check();
			if (--ctx.shapesLeft < 0 || depth > ctx.maxDepth)
				fail('LIMIT_SHAPES', 'VDX shape count or nesting exceeds the configured limit.');
			const target = header(container, shape);
			sheet(target, shape);
			const label = part(shape, 'Text');
			if (label) text(target, label);
			const data = part(shape, 'ForeignData');
			if (data) ctx.picture(target, data);
			contents(target, shape, ctx, depth + 1);
		}
	}
	const connects = part(source, 'Connects');
	if (connects) {
		const container = element(parent, 'Connects');
		for (const item of parts(connects)) if (item.localName === 'Connect') header(container, item);
	}
}
