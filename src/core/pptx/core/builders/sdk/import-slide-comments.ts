/**
 * The comments of slides brought into another deck, with the people who wrote them.
 *
 * A comment names its author by an id of the deck's author list: a number for the classic comments
 * (`ppt/commentAuthors.xml`), a GUID for threaded ones (`ppt/authors.xml`). An author the deck knows
 * is used again; another one is added under a free id. The comment parts themselves are copied with
 * their slides before this runs.
 */
import { createOfficeGuid } from '../../../../crypto/uuid';
import { parseContentTypes } from '../../../../opc/content-types';
import { ensureContentTypeOverride } from '../../../../opc/package';
import { buildXml, elements, parseXml, type XmlElement } from '../../../../xml/index';
import {
	MODERN_AUTHOR_CONTENT_TYPE,
	MODERN_AUTHOR_RELATIONSHIP,
	MODERN_COMMENT_CONTENT_TYPE,
	MODERN_COMMENT_RELATIONSHIP,
} from '../../utils/modern-comment-constants';
import { presentationPart, readDocument, type DeckImport } from './deck-import';

const AUTHORS_PART = 'ppt/commentAuthors.xml';
const AUTHORS_CONTENT_TYPE =
	'application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml';
const THREADED_AUTHORS_PART = 'ppt/authors.xml';

const isThreaded = (type: string) => type === MODERN_COMMENT_RELATIONSHIP;
const isAuthorList = (type: string) => type.endsWith('/commentAuthors');
const isThreadedAuthorList = (type: string) => type === MODERN_AUTHOR_RELATIONSHIP;

const all = (root: XmlElement) => [
	root,
	...(Array.from(root.getElementsByTagName('*')) as XmlElement[]),
];
const named = (root: XmlElement | undefined, name: string) =>
	root ? elements(root).filter(({ localName }) => localName === name) : [];
const text = (node: XmlElement | undefined, name: string) => node?.getAttribute(name)?.trim() ?? '';
const count = (node: XmlElement, name: string) => {
	const value = Number(node.getAttribute(name));
	return Number.isInteger(value) && value >= 0 && value <= 0xffffffff ? value : 0;
};

/** Classic comments: each has a number, counted per author over the whole deck. */
async function importClassicComments(deck: DeckImport, parts: readonly string[]): Promise<void> {
	const { zip } = deck;
	const source = await readDocument(
		deck.sourceZip,
		presentationPart(deck.sourceRels, isAuthorList),
	);
	const authors = new Map(
		named(source?.documentElement, 'cmAuthor').map((author) => [text(author, 'id'), author]),
	);
	const related = presentationPart(deck.destinationRels, isAuthorList);
	const target = related ?? AUTHORS_PART;
	let list = (await readDocument(zip, target))?.documentElement;
	const own = named(list, 'cmAuthor');
	const known = new Map(own.map((author) => [text(author, 'name'), author]));
	// Two people can have one name: the ids of both are taken.
	let lastId = Math.max(-1, ...own.map((author) => count(author, 'id')));

	const authorFor = (id: string, like: XmlElement): XmlElement => {
		const original = authors.get(id);
		// The name the viewer shows for an author the list does not have.
		const name = text(original, 'name') || text(original, 'initials') || `Author ${id}`;
		let author = known.get(name);
		if (author) return author;
		const ns = like.namespaceURI ?? '';
		list ??= parseXml(`<p:cmAuthorLst xmlns:p="${ns}"/>`).documentElement;
		const document = list.ownerDocument!;
		author = original
			? (document.importNode(original, true) as XmlElement)
			: document.createElementNS(ns, 'p:cmAuthor');
		author.setAttribute('id', String((lastId += 1)));
		author.setAttribute('name', name);
		if (!author.hasAttribute('initials')) author.setAttribute('initials', name.slice(0, 1));
		if (!author.hasAttribute('clrIdx')) author.setAttribute('clrIdx', String(lastId % 10));
		author.setAttribute('lastIdx', '0');
		list.appendChild(author);
		known.set(name, author);
		return author;
	};

	for (const part of parts) {
		const document = await readDocument(zip, part);
		const comments = named(document?.documentElement, 'cm');
		if (!document || comments.length === 0) continue;
		const moved = new Map<string, readonly [author: string, number: string]>();
		for (const comment of comments) {
			const before = `${text(comment, 'authorId')} ${text(comment, 'idx')}`;
			const author = authorFor(text(comment, 'authorId'), comment);
			const number = String(count(author, 'lastIdx') + 1);
			author.setAttribute('lastIdx', number);
			comment.setAttribute('authorId', text(author, 'id'));
			comment.setAttribute('idx', number);
			moved.set(before, [text(author, 'id'), number]);
		}
		// A reply of Office 2013 names the comment it answers by author and number.
		for (const reply of all(document.documentElement)) {
			if (reply.localName !== 'parentCm') continue;
			const parent = moved.get(`${text(reply, 'authorId')} ${text(reply, 'idx')}`);
			if (parent) {
				reply.setAttribute('authorId', parent[0]);
				reply.setAttribute('idx', parent[1]);
			} else reply.parentNode?.removeChild(reply);
		}
		zip.file(part, buildXml(document));
	}
	if (!list) return;
	zip.file(target, buildXml(list.ownerDocument!));
	if (!related) deck.relate(target, 'commentAuthors');
	await ensureContentTypeOverride(zip, target, AUTHORS_CONTENT_TYPE);
}

const GUID = /\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}/giu;
const guidKey = (value: string) => value.toUpperCase();

/** Every GUID in the threaded comments `deck` had before. */
async function takenGuids({ zip, imported }: DeckImport): Promise<Set<string>> {
	const added = new Set(imported.values());
	const taken = new Set<string>();
	const types = parseContentTypes(await zip.file('[Content_Types].xml')?.async('string'));
	for (const [name, type] of types.overrides) {
		const part = name.replace(/^\//u, '');
		if (type !== MODERN_COMMENT_CONTENT_TYPE || added.has(part)) continue;
		for (const [guid] of ((await zip.file(part)?.async('string')) ?? '').matchAll(GUID))
			taken.add(guidKey(guid));
	}
	return taken;
}

function freshGuid(taken: Set<string>): string {
	let guid = createOfficeGuid();
	while (taken.has(guidKey(guid))) guid = createOfficeGuid();
	taken.add(guidKey(guid));
	return guid;
}

/** Threaded comments: people and comments have GUIDs, which likes, mentions and tasks repeat. */
async function importThreadedComments(
	deck: DeckImport,
	parts: readonly string[],
	slideIds: ReadonlyMap<string, string>,
): Promise<void> {
	const { zip } = deck;
	const source = await readDocument(
		deck.sourceZip,
		presentationPart(deck.sourceRels, isThreadedAuthorList),
	);
	const sourceRoot = source?.documentElement;
	const authors = new Map(
		named(sourceRoot, 'author').map((author) => [guidKey(text(author, 'id')), author]),
	);
	const related = presentationPart(deck.destinationRels, isThreadedAuthorList);
	const target = related ?? THREADED_AUTHORS_PART;
	let list = (await readDocument(zip, target))?.documentElement;
	const identity = (author: XmlElement) =>
		JSON.stringify(['name', 'userId', 'providerId'].map((name) => text(author, name)));
	const byIdentity = new Map<string, string>();
	const taken = await takenGuids(deck);
	const authorIds = new Set<string>();
	for (const author of named(list, 'author')) {
		byIdentity.set(identity(author), text(author, 'id'));
		authorIds.add(guidKey(text(author, 'id')));
	}
	/** New GUID by the one the source used. */
	const renamed = new Map<string, string>();
	let added = false;
	const placeAuthor = (key: string, author: XmlElement): void => {
		const same = byIdentity.get(identity(author));
		let id = same ?? text(author, 'id');
		if (same === undefined) {
			if (authorIds.has(guidKey(id))) id = freshGuid(taken);
			list ??= parseXml(buildXml(sourceRoot!.cloneNode(false))).documentElement;
			const copy = list.ownerDocument!.importNode(author, true) as XmlElement;
			copy.setAttribute('id', id);
			list.appendChild(copy);
			added = true;
			authorIds.add(guidKey(id));
			byIdentity.set(identity(author), id);
		}
		renamed.set(key, id);
	};

	for (const part of parts) {
		const document = await readDocument(zip, part);
		if (!document) continue;
		const nodes = all(document.documentElement);
		for (const node of nodes) {
			if (node.localName === 'sldMk') {
				const slide = slideIds.get(text(node, 'sldId'));
				if (slide) node.setAttribute('sldId', slide);
			}
			if (node.localName !== 'cm' && node.localName !== 'reply') continue;
			const id = guidKey(text(node, 'id'));
			if (!id) continue;
			if (taken.has(id)) renamed.set(id, freshGuid(taken));
			else taken.add(id);
		}
		for (const node of nodes)
			for (const attribute of Array.from(node.attributes)) {
				if (!attribute.value.includes('{')) continue;
				const value = attribute.value.replace(GUID, (guid) => {
					const key = guidKey(guid);
					const author = authors.get(key);
					if (author && !renamed.has(key)) placeAuthor(key, author);
					return renamed.get(key) ?? guid;
				});
				if (value !== attribute.value) attribute.value = value;
			}
		zip.file(part, buildXml(document));
	}
	if (!list || !added) return;
	zip.file(target, buildXml(list.ownerDocument!));
	if (!related) deck.relate(target, MODERN_AUTHOR_RELATIONSHIP);
	await ensureContentTypeOverride(zip, target, MODERN_AUTHOR_CONTENT_TYPE);
}

/**
 * Give the imported comment parts the authors and ids of the deck.
 *
 * @param parts relationship type by comment part of the source
 * @param slideIds new `p:sldId` id by the one in the source
 */
export async function importSlideComments(
	deck: DeckImport,
	parts: ReadonlyMap<string, string>,
	slideIds: ReadonlyMap<string, string>,
): Promise<void> {
	const targets = (threaded: boolean) =>
		[...parts].flatMap(([part, type]) => {
			const copy = deck.imported.get(part);
			return copy && isThreaded(type) === threaded ? [copy] : [];
		});
	const classic = targets(false);
	const threads = targets(true);
	if (classic.length > 0) await importClassicComments(deck, classic);
	if (threads.length > 0) await importThreadedComments(deck, threads, slideIds);
}
