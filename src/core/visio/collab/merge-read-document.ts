// Reads what a drawing has once: settings, styles, colours, properties, comments, data recordsets,
// validation and the parts that the document and the package refer to.
import { type Find, commentsOf } from './comments';
import type { VersionReader } from './merge-reader';
import { refTo } from './merge-model';
import { type Links, relToken } from './merge-parts';
import { MASTERS_TYPE } from './package';
import { setAttr } from './read-shapes';
import { attrOf, openOf, openRoot, scanContainer } from './scan';

/** Stands in a frame where the items that are merged one by one go. */
export const ITEMS_MARK = '<!--@items-->';
const NONE = '4294967295';
/** Kinds of relationships that this merge reads entry by entry or writes itself, by their ends. */
const OWN = /\/(?:pages|windows|comments|recordsets|validation|document|thumbnail)$/;
const PROPERTIES = [
	['core', /\/core-properties$/, 'coreProperties'],
	['app', /\/extended-properties$/, 'Properties'],
	['custom', /\/custom-properties$/, 'Properties'],
] as const;
/** A macro project, or what adds commands for it: they change together. */
export const isMacroType = (type: string): boolean =>
	/vbaProject|\/ui\/|keyMapCustomizations/i.test(type);

/** `xml` with the children of its element `name` replaced by the mark, and those children. */
function frameOf(xml: string, name: string): { frame: string; items: string[] } | undefined {
	const found = scanContainer(xml, name);
	if (!found) return undefined;
	const text = found.selfClosing ? openRoot(xml) : xml;
	const box = scanContainer(text, name);
	if (!box) return undefined;
	return {
		frame: text.slice(0, box.openEnd) + ITEMS_MARK + text.slice(box.closeStart),
		items: box.children.map((child) => text.slice(child.start, child.end)),
	};
}
const localName = (xml: string): string => /^<(?:[^\s/>:]+:)?([^\s/>]+)/.exec(xml)?.[1] ?? '';

export function readDocument(reader: VersionReader, document: string, find: Find): void {
	const { parts, layout, known } = reader;
	const rels = parts.targets(layout.documentPath);
	const links: Links = { rels, used: new Set() };
	readBody(reader, document, links);
	const counts = new Map<string, number>();
	const relation = (rel: (typeof rels)[number], place: string): void => {
		if (OWN.test(rel.type) || rel.type === MASTERS_TYPE) return;
		const n = counts.get(place + rel.type) ?? 0;
		counts.set(place + rel.type, n + 1);
		const node = isMacroType(rel.type) ? 'macros' : 'package';
		reader.set(node, `${place}/${rel.type}#${n}`, relToken(rel));
	};
	const pathOf = (key: string | undefined): string | undefined =>
		[...parts.keys].find(([, value]) => value === key)?.[0];
	for (const rel of rels) {
		const kind = /\/(comments|recordsets|validation)$/.exec(rel.type)?.[1];
		const path = kind && rel.part && pathOf(rel.part);
		if (path) known.set(kind, path);
		relation(rel, 'document');
	}
	for (const rel of parts.targets('')) {
		const own = PROPERTIES.find(([, type]) => type.test(rel.type));
		const path = own && pathOf(rel.part);
		if (own && path) {
			known.set(own[0], path);
			readProperties(reader, own[0], parts.text(path) ?? '', own[2]);
		} else relation(rel, 'root');
	}
	readComments(reader, find);
	readRecordsets(reader, find);
	readValidation(reader, find);
	const reached = new Set([...parts.keys.keys(), layout.documentPath]);
	for (const [path] of filesOf(reader))
		if (!reached.has(path) && !path.endsWith('.rels') && path !== '[Content_Types].xml')
			reader.set('package', `part/${path}`, parts.key(path));
}
/** Parts besides pages, masters, windows and thumbnails. */
const filesOf = (reader: VersionReader) => [
	...[...reader.snapshot.parts.keys()].map((path) => [path] as const),
	...reader.snapshot.media.map(({ path }) => [path] as const),
];

function readBody(reader: VersionReader, xml: string, links: Links): void {
	const read = frameOf(xml, 'VisioDocument');
	if (!read) throw new Error('The document cannot be read.');
	reader.frames.set('document', read.frame);
	const counts = new Map<string, number>();
	for (const item of read.items) {
		const name = localName(item);
		const n = counts.get(name) ?? 0;
		counts.set(name, n + 1);
		const list = n === 0 ? frameOf(item, name) : undefined;
		if (list && name === 'DocumentSettings') {
			reader.attributes('doc', 'settings', openOf(item), (attribute, value) => {
				const page = attribute === 'TopPage' ? reader.keys.findPage(value) : undefined;
				return page === undefined ? value : refTo(page);
			});
			for (const child of list.items)
				reader.set('doc', `settings/${localName(child)}`, { pos: 0, xml: child });
		} else if (list && (name === 'Colors' || name === 'FaceNames')) {
			reader.frames.set(name, list.frame);
			for (const [i, child] of list.items.entries()) {
				const id = attrOf(openOf(child), name === 'Colors' ? 'IX' : 'NameU');
				reader.set('doc', `${name}/${id ?? `#${i}`}`, { pos: i, xml: child });
			}
		} else if (list && name === 'StyleSheets') {
			reader.frames.set(name, list.frame);
			for (const [i, child] of list.items.entries()) readStyle(reader, child, i, links);
		} else if (name === 'DocumentSheet') reader.sheet('doc', 'sheet/', item, name, links);
		else reader.set('doc', `x/${name}#${n}`, { pos: 0, xml: reader.parts.inline(item, links) });
	}
}

function readStyle(reader: VersionReader, xml: string, pos: number, links: Links): void {
	const id = attrOf(openOf(xml), 'ID');
	const node = id === undefined ? undefined : reader.style(id);
	if (node === undefined) throw new Error('A style cannot be read.');
	reader.set(node, '#id', id!);
	reader.set(node, '#pos', pos);
	reader.sheet(node, '', xml, 'StyleSheet', links);
}

function readProperties(reader: VersionReader, kind: string, xml: string, root: string): void {
	const read = frameOf(xml, root);
	if (!read) return;
	reader.frames.set(kind, read.frame);
	for (const [pos, item] of read.items.entries()) {
		const name = kind === 'custom' ? attrOf(openOf(item), 'name') : /^<([^\s/>]+)/.exec(item)?.[1];
		// The number of a custom property says nothing and is given anew.
		const value = kind === 'custom' ? setAttr(item, 'pid', '') : item;
		reader.set('props', `${kind}/${name ?? `#${pos}`}`, { pos, xml: value });
	}
}

function readComments(reader: VersionReader, find: Find): void {
	const path = reader.known.get('comments');
	const xml = path && reader.parts.text(path);
	if (!xml) return;
	reader.frames.set('comments', xml);
	for (const [name, comment] of commentsOf(xml, find)) {
		const node = `comment:${encodeURIComponent(name)}`;
		reader.set(node, '#tag', JSON.stringify(comment));
	}
}

/** The nodes that an element names by `PageID` and `ShapeID`. */
function targetOf(tag: string, find: Find): string | undefined {
	const [page, shape] = ['PageID', 'ShapeID'].map((name) => {
		const id = attrOf(tag, name);
		return id === NONE ? undefined : id;
	});
	const { p, s } = find(page ?? '', shape);
	if (p === undefined || (shape !== undefined && s === undefined)) return undefined;
	return s === undefined ? p : `${p}/${s}`;
}

function readRecordsets(reader: VersionReader, find: Find): void {
	const path = reader.known.get('recordsets');
	const read = path && frameOf(reader.parts.text(path) ?? '', 'DataRecordSets');
	if (!path || !read) return;
	reader.frames.set('recordsets', read.frame);
	const links: Links = { rels: reader.parts.targets(path), used: new Set() };
	for (const [pos, item] of read.items.entries()) {
		const id = attrOf(openOf(item), 'ID') ?? '';
		const own = `data:s${id}`;
		const isKnown = !reader.base || reader.base.entries.has(`${own}|#tag`);
		const node = isKnown ? own : `data:${reader.side}.${id}`;
		let rest = '';
		let copied = 0;
		for (const child of scanContainer(item, localName(item))?.children ?? []) {
			if (child.name !== 'RowMap' && child.name !== 'RefreshConflict') continue;
			const text = item.slice(child.start, child.end);
			rest += item.slice(copied, child.start);
			copied = child.end;
			const target = targetOf(openOf(text), find);
			if (target !== undefined) {
				const row = child.name === 'RowMap' ? '' : `/${attrOf(openOf(text), 'RowID') ?? ''}`;
				reader.set(node, `${child.name}/${target}${row}`, text);
			}
		}
		rest += item.slice(copied);
		reader.set(node, '#tag', localName(item));
		reader.set(node, '#id', id);
		reader.set(node, '#pos', pos);
		reader.set(node, 'set', { pos, xml: setAttr(reader.parts.inline(rest, links), 'ID', '') });
	}
}

function readValidation(reader: VersionReader, find: Find): void {
	const path = reader.known.get('validation');
	const xml = path && reader.parts.text(path);
	if (!xml) return;
	const text = xml.replace(/<(?:\w+:)?IssueTarget\b[^>]*>/g, (tag) => {
		const target = targetOf(tag, find);
		return target === undefined ? tag : setAttr(tag, 'PageID', refTo(target));
	});
	reader.set('package', 'validation', { pos: 0, xml: text.replace(/^<\?xml[^>]*\?>\s*/, '') });
}
