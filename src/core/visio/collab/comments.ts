// Comments merge one by one, although the room keeps their part whole, as released editors read
// and write it. Beside the part, each comment is an entry of `visio:comments`: its element, its
// author, and the keys of the page and shape it is on. The entry '' holds the hash of the part the
// entries were written with. While that part is the room's, the entries say which comments there
// are, so nobody's write or undo takes another person's comment away. When an earlier release has
// written the part since, its comments count, and entries it does not have are added: a comment
// then comes back, but no entry is lost. A comment whose shape is gone stays in the room unseen,
// and shows again when the deletion is undone.
//
// This code is fetched when a drawing has comments (connector-repair.ts). A peer without it writes
// the part alone, as an earlier release does.
import type { DrawingKeys } from './keys';
import {
	CONTENT_TYPES,
	decoder,
	declaredType,
	encoder,
	fromBase64,
	isCommentsPart,
	parseRelationships,
	toBase64,
	withOverrides,
} from './package';
import type { ResolvedDrawing } from './read';
import { compare } from './read-ids';
import { setAttr } from './read-shapes';
import { hashTexts } from './read-util';
import { attrOf, openRoot, scanContainer } from './scan';
import { type SharedDrawing, isRecord, sameRecord, setIfChanged, str } from './schema';

/** As many as a drawing may have (../comments.ts). */
const MAX_COMMENTS = 10_000;
const TYPE = 'application/vnd.ms-visio.comments+xml';
const RELATIONSHIP = 'http://schemas.microsoft.com/visio/2010/relationships/comments';

interface Comment {
	/** The `CommentEntry` and the `AuthorEntry` it names ('' when there is none). */
	x: string;
	a: string;
	/** Keys of the page and the shape; absent when the author knew none for the number. */
	p?: string;
	s?: string;
}
type Find = (pageId: string, shapeId: string | undefined) => Pick<Comment, 'p' | 's'>;
type Pages = readonly { key: string; id: string; shapes: readonly { key: string; id: string }[] }[];

const entriesOf = (xml: string, list: string): string[] =>
	(scanContainer(xml, list)?.children ?? []).map((span) => xml.slice(span.start, span.end));
/** Attributes are read from the opening tag alone, never from the text of a comment. */
const openOf = (entry: string): string => /^<(?:"[^"]*"|'[^']*'|[^>"'])*>/.exec(entry)?.[0] ?? '';
const nameOf = (author: string): string => setAttr(author, 'ID', '');

/** The comments of a part, by a name that lasts: when and by whom each was made. */
function commentsOf(xml: string, find: Find): Map<string, Comment> {
	const authors = new Map(entriesOf(xml, 'AuthorList').map((a) => [attrOf(openOf(a), 'ID'), a]));
	const comments = new Map<string, Comment>();
	const counts = new Map<string, number>();
	for (const x of entriesOf(xml, 'CommentList').slice(0, MAX_COMMENTS)) {
		const tag = openOf(x);
		const a = authors.get(attrOf(tag, 'AuthorID')) ?? '';
		const by = openOf(a);
		const name = [attrOf(tag, 'Date'), attrOf(by, 'Name'), attrOf(by, 'Initials')].join('|');
		const count = (counts.get(name) ?? 0) + 1;
		counts.set(name, count);
		comments.set(count === 1 ? name : `${name}|${count}`, {
			x,
			a,
			...find(attrOf(tag, 'PageID') ?? '', attrOf(tag, 'ShapeID')),
		});
	}
	return comments;
}

const findLocal =
	(keys: DrawingKeys): Find =>
	(pageId, shapeId) => {
		const p = keys.findPage(pageId);
		const s = p !== undefined && shapeId !== undefined ? keys.findShape(p, shapeId) : undefined;
		return { ...(p !== undefined && { p }), ...(s !== undefined && { s }) };
	};

/**
 * Writes the comments that this peer added, changed or removed, with the part they are in.
 * `before` is the part it last wrote or applied.
 */
export function writeComments(
	{ comments }: SharedDrawing,
	keys: DrawingKeys,
	before: Uint8Array | undefined,
	data: Uint8Array,
	part: string,
): void {
	const [was, now] = [before, data].map((bytes) =>
		commentsOf(bytes ? decoder.decode(bytes) : '', findLocal(keys)),
	);
	for (const [key, comment] of now!)
		if (!sameRecord(was!.get(key), comment)) setIfChanged(comments, key, comment);
	for (const key of was!.keys()) if (!now!.has(key) && comments.has(key)) comments.delete(key);
	comments.set('', hashTexts([part]));
}

/**
 * Gives every comment of the room its entry before this peer changes one, when the part came from
 * an earlier release or from before there were entries. No undo history may hold it: undoing an
 * edit would take the entries of everybody else's comments with it.
 */
export function prepareComments(
	{ parts, comments }: SharedDrawing,
	path: string,
	read: () => ResolvedDrawing | undefined,
): void {
	const part = str(parts.get(path));
	if (part === undefined || comments.get('') === hashTexts([part])) return;
	const drawing = read();
	const merged = drawing?.parts.get(path);
	if (!drawing || merged === undefined) return;
	const xml = decoder.decode(fromBase64(merged));
	for (const [key, comment] of commentsOf(xml, findIn(drawing.pages)))
		setIfChanged(comments, key, comment);
	comments.set('', hashTexts([part]));
}

const findIn = (pages: Pages): Find => {
	const byId = new Map(
		pages.map((page) => [
			page.id,
			{ p: page.key, ids: new Map(page.shapes.map((s) => [s.id, s])) },
		]),
	);
	return (pageId, shapeId) => {
		const page = byId.get(pageId);
		const s = page?.ids.get(shapeId ?? '')?.key;
		return { ...(page && { p: page.p }), ...(s !== undefined && { s }) };
	};
};

/** One whole element of the given name, as a peer must send it, or ''. */
const element = (value: unknown, name: string): string => {
	const xml = str(value) ?? '';
	const spans = scanContainer(`<L>${xml}</L>`, 'L')?.children;
	const [span] = spans ?? [];
	return spans?.length === 1 && span!.name === name && span!.end - span!.start === xml.length
		? xml
		: '';
};
function commentEntry(value: unknown): Comment | undefined {
	if (!isRecord(value)) return undefined;
	const x = element(value.x, 'CommentEntry');
	const [p, s] = [str(value.p), str(value.s)];
	return x
		? {
				x,
				a: element(value.a, 'AuthorEntry'),
				...(p !== undefined && { p }),
				...(s !== undefined && { s }),
			}
		: undefined;
}

/** `xml` with the children of its element `name` replaced. */
function fill(xml: string, name: string, inner: string): string {
	const box = scanContainer(xml, name);
	if (!box) return xml;
	const whole = openRoot(xml.slice(box.start, box.end));
	return (
		xml.slice(0, box.start) +
		openOf(whole) +
		inner +
		whole.slice(whole.lastIndexOf('</')) +
		xml.slice(box.end)
	);
}

/** Puts the merged comments of the room into `parts`, the same for every peer. */
export function resolveComments(
	{ comments }: SharedDrawing,
	parts: Map<string, string>,
	pages: Pages,
): void {
	const path = [...parts.keys()].find(isCommentsPart);
	if (path === undefined || !comments.size) return;
	const part = parts.get(path)!;
	const xml = decoder.decode(fromBase64(part));
	const own = commentsOf(xml, findIn(pages));
	const current = comments.get('') === hashTexts([part]);
	const merged = [
		...[...own].map(([key, comment]) => (current ? commentEntry(comments.get(key)) : comment)),
		...[...comments.keys()]
			.filter((key) => !own.has(key))
			.sort(compare)
			.map((key) => commentEntry(comments.get(key))),
	];

	const ids = new Map<string, string>();
	for (const page of pages) {
		ids.set(page.key, page.id);
		for (const shape of page.shapes) ids.set(`${page.key}/${shape.key}`, shape.id);
	}
	const authors = entriesOf(xml, 'AuthorList');
	const authorIds = new Map(authors.map((a) => [nameOf(a), attrOf(openOf(a), 'ID') ?? '']));
	const used = new Set<string>();
	/** `id`, or the first free number when another entry has it. */
	const unique = (id: string, taken: ReadonlySet<string>): string => {
		for (let n = taken.size; taken.has(id); n++) id = String(n);
		return id;
	};
	const list: string[] = [];
	for (const comment of merged) {
		if (!comment || list.length >= MAX_COMMENTS) continue;
		const { x, a, p, s } = comment;
		const page = p === undefined ? undefined : ids.get(p);
		const shape = s === undefined ? undefined : ids.get(`${p}/${s}`);
		// What it is on was deleted.
		if ((p !== undefined && page === undefined) || (s !== undefined && shape === undefined))
			continue;
		const open = openOf(x);
		let tag = open;
		if (page !== undefined) tag = setAttr(tag, 'PageID', page);
		if (shape !== undefined) tag = setAttr(tag, 'ShapeID', shape);
		const id = attrOf(tag, 'CommentID');
		if (id !== undefined) {
			const next = unique(id, used);
			used.add(next);
			tag = setAttr(tag, 'CommentID', next);
		}
		if (a) {
			let author = authorIds.get(nameOf(a));
			if (author === undefined) {
				author = unique(attrOf(openOf(a), 'ID') ?? '0', new Set(authorIds.values()));
				authorIds.set(nameOf(a), author);
				authors.push(setAttr(a, 'ID', author));
			}
			tag = setAttr(tag, 'AuthorID', author);
		}
		list.push(tag + x.slice(open.length));
	}
	if (list.join('') !== entriesOf(xml, 'CommentList').join(''))
		parts.set(
			path,
			toBase64(
				encoder.encode(
					fill(fill(xml, 'CommentList', list.join('')), 'AuthorList', authors.join('')),
				),
			),
		);
	if (list.length) linkComments(parts, path);
}

/** Undoing the first comment takes the link to the part away, also when others have commented since. */
function linkComments(parts: Map<string, string>, path: string): void {
	const edit = (name: string | undefined, change: (xml: string) => string): void => {
		const part = parts.get(name ?? '');
		if (part === undefined) return;
		const xml = decoder.decode(fromBase64(part));
		const next = change(xml);
		if (next !== xml) parts.set(name!, toBase64(encoder.encode(next)));
	};
	edit(CONTENT_TYPES, (xml) =>
		declaredType(xml, path)?.type === TYPE ? xml : withOverrides(xml, TYPE, [path]),
	);
	edit(
		[...parts.keys()].find((name) => /(?:^|\/)_rels\/document\.xml\.rels$/i.test(name)),
		(xml) => {
			const all = parseRelationships(xml);
			if (all.some(({ type }) => type === RELATIONSHIP)) return xml;
			let id = 'rIdComments';
			while (all.some((rel) => rel.id === id)) id += '1';
			const open = openRoot(xml);
			const close = open.lastIndexOf('</');
			return `${open.slice(0, close)}<Relationship Id="${id}" Type="${RELATIONSHIP}" Target="/${path}"/>${open.slice(close)}`;
		},
	);
}
