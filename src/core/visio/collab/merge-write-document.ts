// Writes what a drawing has once: the document part, properties, comments, data recordsets,
// validation, window settings and the parts that the document and the package refer to.
import { resolveComments } from './comments';
import { type Value, isMaster, isScope, refIn } from './merge-model';
import { inOrder } from './merge-numbers';
import { readToken } from './merge-parts';
import type { Version } from './merge-read';
import { ITEMS_MARK } from './merge-read-document';
import { type DrawingWriter, withNamespaces } from './merge-write';
import { PartLinks } from './merge-write-parts';
import { decoder, dirName, encoder, fromBase64, relativeTarget, toBase64 } from './package';
import { setAttr } from './read-shapes';
import { hashTexts } from './read-util';
import { attrOf, openOf } from './scan';
import type { SharedDrawing } from './schema';

const DOCUMENT_TYPE = 'http://schemas.microsoft.com/visio/2010/relationships/document';
const VISIO_TYPE = 'http://schemas.microsoft.com/visio/2010/relationships/';

/** The items of a list in the order of the stored version, those of the other one after them. */
function itemsOf(
	paths: ReadonlyMap<string, Value> | undefined,
	prefix: string,
): [string, string][] {
	const items = [...(paths ?? [])].flatMap(([path, value]) =>
		path.startsWith(prefix) && typeof value === 'object'
			? [{ path: path.slice(prefix.length), pos: value.pos, xml: value.xml ?? '' }]
			: [],
	);
	return items
		.sort((a, b) => a.pos - b.pos || (a.path < b.path ? -1 : 1))
		.map(({ path, xml }) => [path, xml]);
}

const frameIn = (writer: DrawingWriter, name: string): string | undefined => {
	const frames = writer.versions.map((version) => version.frames.get(name));
	const own = frames.find((frame) => frame !== undefined);
	return own === undefined ? undefined : withNamespaces(own, frames);
};
const fill = (frame: string, items: string): string => frame.replace(ITEMS_MARK, () => items);

export function writeDocument(writer: DrawingWriter, links: PartLinks): void {
	const [stored] = writer.versions;
	const { documentPath } = stored.layout;
	const { parts, nodes } = writer;
	parts.put(documentPath, documentXml(writer, links), parts.typeOf(documentPath));
	const root = new PartLinks('', parts);
	root.add(DOCUMENT_TYPE, documentPath);
	for (const node of ['package', 'macros'])
		for (const [path, value] of nodes.get(node) ?? []) {
			if (path.startsWith('part/')) parts.place(String(value), path.slice(5));
			else if (path.startsWith('document/')) links.id(readToken(String(value)));
			else if (path.startsWith('root/')) root.id(readToken(String(value)));
		}
	const dir = dirName(documentPath);
	const own = (kind: string, text: string | undefined): void => {
		const path = writer.versions.map(({ known }) => known.get(kind)).find((name) => name);
		if (text === undefined || path === undefined) return;
		const at = parts.reserve(path);
		const type = parts.typeOf(path);
		const relations = new PartLinks(at, parts);
		parts.put(at, relations.fill(text), type);
		relations.write();
		const relation = PROPERTY_TYPES[kind];
		if (relation) root.add(relation, at);
		else links.add(VISIO_TYPE + kind, relativeTarget(dir, at));
	};
	for (const kind of Object.keys(PROPERTY_TYPES)) own(kind, propertiesXml(writer, kind));
	own('comments', commentsXml(writer));
	own('recordsets', recordsetsXml(writer));
	own('validation', validationXml(writer));
	writeLocal(writer, root, links);
	root.write();
}
const PROPERTY_TYPES: Readonly<Record<string, string>> = {
	core: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
	app: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
	custom: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
};

function documentXml(writer: DrawingWriter, links: PartLinks): string {
	const { nodes } = writer;
	const doc = nodes.get('doc') ?? new Map<string, Value>();
	const list = (name: string, items: string): string => {
		const frame = frameIn(writer, name);
		return frame === undefined ? '' : fill(frame, items);
	};
	const text = (prefix: string): string =>
		itemsOf(doc, prefix)
			.map(([, xml]) => xml)
			.join('');
	let settings = '';
	if (doc.has('settings#tag')) {
		let open = writer.tag('doc', 'settings');
		// The page that was in front may be gone.
		if (doc.has('settings@TopPage') && attrOf(open, 'TopPage') === undefined) {
			const first = firstPage(writer);
			if (first !== undefined) open = open.replace(/>$/, () => ` TopPage="${first}">`);
		}
		settings = `${open}${text('settings/')}</${String(doc.get('settings#tag'))}>`;
	}
	const styles = inOrder(
		nodes,
		[...nodes.keys()].filter((node) => node.startsWith('style:')),
	);
	const body = [
		settings,
		list('Colors', text('Colors/')),
		list('FaceNames', text('FaceNames/')),
		list('StyleSheets', styles.map((node) => writer.sheet(node, '')).join('')),
		writer.sheet('doc', 'sheet/'),
		writer.text(text('x/')),
	];
	return links.fill(fill(frameIn(writer, 'document')!, body.join('')));
}

function firstPage(writer: DrawingWriter): string | undefined {
	const pages = [...writer.nodes.keys()].filter((node) => isScope(node) && !isMaster(node));
	const isFront = (page: string) =>
		!/^(?:1|true)$/.test(String(writer.nodes.get(page)!.get('@Background')));
	const ordered = inOrder(writer.nodes, pages);
	return writer.number(ordered.find(isFront) ?? ordered[0]);
}

function propertiesXml(writer: DrawingWriter, kind: string): string | undefined {
	const frame = frameIn(writer, kind);
	if (frame === undefined) return undefined;
	let pid = 2;
	const items = itemsOf(writer.nodes.get('props'), `${kind}/`).map(([, xml]) =>
		kind === 'custom' ? setAttr(xml, 'pid', String(pid++)) : xml,
	);
	return fill(frame, items.join(''));
}

function commentsXml(writer: DrawingWriter): string | undefined {
	const frame = frameIn(writer, 'comments');
	if (frame === undefined) return undefined;
	const comments = new Map<string, unknown>();
	for (const [node, paths] of writer.nodes)
		if (node.startsWith('comment:'))
			comments.set(decodeURIComponent(node.slice(8)), JSON.parse(String(paths.get('#tag'))));
	const pages = [...writer.nodes.keys()]
		.filter((node) => isScope(node) && !isMaster(node))
		.map((page) => ({
			key: page,
			id: writer.number(page)!,
			shapes: writer.shapesOf(page).map((node) => ({
				key: node.slice(page.length + 1),
				id: writer.number(node)!,
			})),
		}));
	// The entries say which comments there are; the part gives the order and the authors.
	const path = 'visio/comments.xml';
	const files = new Map([[path, toBase64(encoder.encode(frame))]]);
	comments.set('', hashTexts([files.get(path)!]));
	resolveComments({ comments } as unknown as SharedDrawing, files, pages);
	return decoder.decode(fromBase64(files.get(path)!));
}

/** `tag` with `PageID` and `ShapeID` for a page or a shape, or none when that is gone. */
function targetTag(writer: DrawingWriter, tag: string, target: string): string | undefined {
	const [page, shape] = target.split('/');
	const ids = [writer.number(page), shape === undefined ? undefined : writer.number(target)];
	if (ids[0] === undefined || (shape !== undefined && ids[1] === undefined)) return undefined;
	const next = setAttr(tag, 'PageID', ids[0]);
	return ids[1] === undefined ? next : setAttr(next, 'ShapeID', ids[1]);
}

function recordsetsXml(writer: DrawingWriter): string | undefined {
	const { nodes } = writer;
	const sets = inOrder(
		nodes,
		[...nodes.keys()].filter((node) => node.startsWith('data:')),
	);
	const frame = frameIn(writer, 'recordsets');
	if (!sets.length || frame === undefined) return undefined;
	const items = sets.map((node) => {
		const paths = nodes.get(node)!;
		const set = paths.get('set');
		const xml = typeof set === 'object' ? (set.xml ?? '') : '';
		const maps = [...paths].flatMap(([path, value]) => {
			if (!/^(?:RowMap|RefreshConflict)\//.test(path)) return [];
			const text = String(value);
			const open = openOf(text);
			const tag = targetTag(writer, open, path.split('/').slice(1, 3).join('/'));
			return tag === undefined ? [] : [tag + text.slice(open.length)];
		});
		const end = xml.lastIndexOf('</');
		return setAttr(xml.slice(0, end) + maps.join('') + xml.slice(end), 'ID', writer.number(node)!);
	});
	const next = Math.max(...sets.map((node) => Number(writer.number(node)))) + 1;
	const text = fill(frame, items.join(''));
	const head = text.search(/<[^?!]/);
	const open = openOf(text.slice(head));
	const free = Math.max(next, Number(attrOf(open, 'NextID') ?? 0));
	return (
		text.slice(0, head) + setAttr(open, 'NextID', String(free)) + text.slice(head + open.length)
	);
}

function validationXml(writer: DrawingWriter): string | undefined {
	const value = writer.nodes.get('package')?.get('validation');
	if (typeof value !== 'object') return undefined;
	const gone = '<!--@gone-->';
	return `<?xml version="1.0" encoding="utf-8"?>\n${(value.xml ?? '')
		.replace(/<(?:\w+:)?IssueTarget\b[^>]*>/g, (tag) => {
			const target = refIn(attrOf(tag, 'PageID'));
			return target === undefined ? tag : (targetTag(writer, tag, target) ?? gone);
		})
		// An issue goes with what it is about.
		.replace(/<((?:\w+:)?Issue)\b[^>]*>(?:(?!<\/\1>)[\s\S])*<\/\1>/g, (issue) =>
			issue.includes(gone) ? '' : issue,
		)}`;
}

/** Window settings and thumbnails: the stored ones, unless only this device's changed. */
function writeLocal(writer: DrawingWriter, root: PartLinks, links: PartLinks): void {
	const [stored, own, base] = writer.versions;
	const { parts } = writer;
	const same = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
		a === b || (!!a && !!b && a.length === b.length && a.every((byte, i) => byte === b[i]));
	const find = (version: Version, kind: 'windows' | 'thumbnail') =>
		[...version.local].find(([path]) => /windows\.xml$/i.test(path) === (kind === 'windows'));
	for (const kind of ['windows', 'thumbnail'] as const) {
		const [theirs, mine, before] = [stored, own, base].map((version) => find(version, kind));
		const isMine = same(theirs?.[1], before?.[1]) && !same(mine?.[1], before?.[1]);
		const [version, item] = isMine ? [own, mine] : [stored, theirs];
		if (!item) continue;
		const [path, data] = item;
		const at = parts.reserve(path);
		const text = kind === 'windows' ? windowsXml(writer, version, decoder.decode(data)) : undefined;
		parts.put(at, text ?? data, parts.typeOf(path));
		if (kind === 'windows')
			links.add(`${VISIO_TYPE}windows`, relativeTarget(dirName(stored.layout.documentPath), at));
		else
			root.add(
				'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail',
				at,
			);
	}
}

/** A window shows a page by number: the page may have another number now, or be gone. */
function windowsXml(writer: DrawingWriter, { keys }: Version, xml: string): string {
	return xml.replace(/<(?:\w+:)?Window\b[^>]*>/g, (tag) => {
		const id = attrOf(tag, 'Page');
		if (id === undefined) return tag;
		return setAttr(tag, 'Page', writer.number(keys.findPage(id)) ?? firstPage(writer) ?? id);
	});
}
