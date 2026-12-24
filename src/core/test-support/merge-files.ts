// Test-only: edits the parts of a real Office file as a second author would, and checks a merged
// file as strictly as Office reads it. Used by the merge tests of Word and PowerPoint.
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { contentTypeForPart, parseContentTypes } from '../opc/content-types';
import { parseRelationships, relationshipsPartFor, resolvePartPath } from '../opc/relationships';
import { NS } from '../xml/namespaces';
import { buildXml, parseXml } from '../xml/xml';

/** The bytes of a file in the repository, by its path from the root. */
export const repositoryFile = (path: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`../../../${path}`, import.meta.url)));

/** Numbers that look random and are the same in every run. */
export function seededRandom(seed: number): (below: number) => number {
	let state = seed;
	return (below) => {
		state = (state * 48271) % 2147483647;
		return state % below;
	};
}

export const everyElement = (root: Element | Document): Element[] =>
	Array.from(root.getElementsByTagName('*'));
export const named = (root: Element | Document, name: string): Element[] =>
	everyElement(root).filter(({ localName }) => localName === name);
/** The elements that hold text; the data of a SmartArt has others that are called `t` too. */
export const texts = (root: Element | Document): Element[] =>
	named(root, 't').filter((node) => !everyElement(node).length);
/** An attribute by its local name, whatever its prefix. */
export const attr = (element: Element, name: string): string | undefined =>
	Array.from(element.attributes).find((own) => (own.localName ?? own.name) === name)?.value;
export const setAttr = (element: Element, name: string, value: string): void => {
	const own = Array.from(element.attributes).find((entry) => entry.localName === name);
	if (own) own.value = value;
	else element.setAttribute(name, value);
};
export const remove = (element: Element): void => {
	element.parentNode!.removeChild(element);
};
export const insertAfter = (element: Element, added: Element): Element => {
	if (element.nextSibling !== added) element.parentNode!.insertBefore(added, element.nextSibling);
	return added;
};

/** One version of a file while it is edited. */
export class EditedFile {
	readonly zip: JSZip;
	readonly #docs = new Map<string, Document>();
	private constructor(zip: JSZip) {
		this.zip = zip;
	}
	static async open(bytes: Uint8Array): Promise<EditedFile> {
		const zip = await JSZip.loadAsync(bytes);
		const file = new EditedFile(zip);
		for (const name of file.names)
			if (/\.(?:xml|rels)$/u.test(name))
				file.#docs.set(name, parseXml(await zip.file(name)!.async('string')));
		return file;
	}
	get names(): string[] {
		return Object.keys(this.zip.files).filter((name) => !this.zip.files[name]!.dir);
	}
	doc(path: string): Document {
		const doc = this.#docs.get(path);
		if (!doc) throw new Error(`No ${path}`);
		return doc;
	}
	set(path: string, content: string | Uint8Array): void {
		if (typeof content === 'string') this.#docs.set(path, parseXml(content));
		this.zip.file(path, content);
	}
	/** Puts another item of the file in place of one. */
	copy(from: string, to: string): void {
		const [item, old] = [this.zip.files[from]!, this.zip.files[to]!];
		this.zip.files[to] = Object.assign(
			Object.create(Object.getPrototypeOf(item) as object) as JSZip.JSZipObject,
			item,
			{ name: old.name },
		);
	}
	drop(path: string): void {
		this.#docs.delete(path);
		this.zip.remove(path);
	}
	/** The parts of a relationship type that `owner` names, with their ids. */
	links(owner: string, kind: string) {
		return named(this.doc(relationshipsPartFor(owner)), 'Relationship')
			.filter((node) => node.getAttribute('Type')!.endsWith(`/${kind}`))
			.map((node) => ({
				node,
				id: node.getAttribute('Id')!,
				path: resolvePartPath(owner, node.getAttribute('Target')!),
			}));
	}
	addLink(owner: string, id: string, type: string, target: string): void {
		const root = this.doc(relationshipsPartFor(owner)).documentElement;
		const node = root.ownerDocument.createElementNS(NS.rels, 'Relationship');
		for (const [name, value] of [
			['Id', id],
			['Type', type],
			['Target', target],
		] as const)
			node.setAttribute(name, value);
		root.appendChild(node);
	}
	addType(path: string, type: string): void {
		const root = this.doc('[Content_Types].xml').documentElement;
		const node = root.ownerDocument.createElementNS(NS.contentTypes, 'Override');
		node.setAttribute('PartName', `/${path}`);
		node.setAttribute('ContentType', type);
		root.appendChild(node);
	}
	/** Numbers the relationships of a part anew, as Office does whenever it saves. */
	renumber(owner: string, first: number): void {
		const ids = new Map<string, string>();
		named(this.doc(relationshipsPartFor(owner)), 'Relationship').forEach((node, at) => {
			ids.set(node.getAttribute('Id')!, `rId${first + at}`);
			node.setAttribute('Id', `rId${first + at}`);
		});
		for (const element of everyElement(this.doc(owner)))
			for (const own of Array.from(element.attributes))
				if (own.namespaceURI === NS.r && ids.has(own.value)) own.value = ids.get(own.value)!;
	}
	/** Names the parts that match `pattern` anew in the given order, as Office does when it saves. */
	rename(pattern: RegExp, order: readonly string[] = this.names): void {
		const old = [...new Set([...order, ...this.names])].filter((name) => pattern.test(name));
		const names = new Map(
			old.map((name, at) => [name, name.replace(/\d*(\.\w+)$/u, `${at + 1}$1`)]),
		);
		const owners = this.names
			.filter((name) => name.endsWith('.rels'))
			.map((rels) => ({ rels, owner: rels.replace('_rels/', '').replace(/\.rels$/u, '') }));
		for (const { rels, owner } of owners)
			for (const node of named(this.doc(rels), 'Relationship')) {
				if (node.getAttribute('TargetMode') === 'External') continue;
				const next = names.get(resolvePartPath(owner, node.getAttribute('Target')!));
				if (next) node.setAttribute('Target', `/${next}`);
			}
		for (const node of named(this.doc('[Content_Types].xml'), 'Override')) {
			const next = names.get(node.getAttribute('PartName')!.slice(1));
			if (next) node.setAttribute('PartName', `/${next}`);
		}
		const moved = old.flatMap((name) => [
			[name, names.get(name)!] as const,
			[relationshipsPartFor(name), relationshipsPartFor(names.get(name)!)] as const,
		]);
		const items = moved
			.filter(([name]) => this.zip.files[name])
			.map(([name, next]) => ({
				name,
				next,
				item: this.zip.files[name]!,
				doc: this.#docs.get(name),
			}));
		for (const { name } of items) {
			delete this.zip.files[name];
			this.#docs.delete(name);
		}
		for (const { next, item, doc } of items) {
			this.zip.files[next] = Object.assign(
				Object.create(Object.getPrototypeOf(item) as object) as JSZip.JSZipObject,
				item,
				{ name: next },
			);
			if (doc) this.#docs.set(next, doc);
		}
	}
	/** Removes the parts that nothing names any more, as Office does whenever it saves. */
	prune(): void {
		const reached = new Set(['[Content_Types].xml', '_rels/.rels']);
		const visit = (owner: string) => {
			const rels = relationshipsPartFor(owner);
			if (!this.#docs.has(rels)) return;
			reached.add(rels);
			for (const node of named(this.doc(rels), 'Relationship')) {
				const path = resolvePartPath(owner, node.getAttribute('Target')!);
				if (node.getAttribute('TargetMode') === 'External' || reached.has(path)) continue;
				reached.add(path);
				visit(path);
			}
		};
		visit('');
		for (const name of this.names) if (!reached.has(name)) this.drop(name);
		for (const node of named(this.doc('[Content_Types].xml'), 'Override'))
			if (!reached.has(node.getAttribute('PartName')!.slice(1))) remove(node);
	}
	bytes(): Promise<Uint8Array> {
		for (const [path, doc] of this.#docs) this.zip.file(path, buildXml(doc));
		return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
	}
}

/** Edits a copy of a file. */
export async function editFile(
	bytes: Uint8Array,
	edit: (file: EditedFile) => void,
): Promise<Uint8Array> {
	const file = await EditedFile.open(bytes);
	edit(file);
	return file.bytes();
}

const repeated = (values: readonly (string | undefined)[]) =>
	values.filter((value, at) => value !== undefined && values.indexOf(value) !== at);

function auditText(path: string, file: EditedFile, faults: string[]): void {
	const root = file.doc(path).documentElement;
	const known = (part: string, entry: string, id: string) =>
		file.names.includes(part)
			? new Set(named(file.doc(part), entry).map((node) => attr(node, id)))
			: new Set<string | undefined>();
	const check = (names: readonly string[], ids: ReadonlySet<string | undefined>, id: string) => {
		for (const name of names)
			for (const node of named(root, name))
				if (!ids.has(attr(node, id))) faults.push(`${path}: ${name} ${attr(node, id)} is missing`);
	};
	check(['footnoteReference'], known('word/footnotes.xml', 'footnote', 'id'), 'id');
	check(['endnoteReference'], known('word/endnotes.xml', 'endnote', 'id'), 'id');
	check(
		['commentReference', 'commentRangeStart', 'commentRangeEnd'],
		known('word/comments.xml', 'comment', 'id'),
		'id',
	);
	check(['numId'], known('word/numbering.xml', 'num', 'numId').add('0'), 'val');
	check(['pStyle', 'rStyle', 'tblStyle'], known('word/styles.xml', 'style', 'styleId'), 'val');
	for (const [start, end] of [
		['bookmarkStart', 'bookmarkEnd'],
		['commentRangeStart', 'commentRangeEnd'],
	] as const) {
		const [open, close] = [start, end].map((name) => named(root, name).map((el) => attr(el, 'id')));
		if (open!.sort().join() !== close!.sort().join()) faults.push(`${path}: half of a ${start}`);
	}
	for (const name of ['bookmarkStart', 'commentReference', 'footnoteReference'])
		for (const id of repeated(named(root, name).map((node) => attr(node, 'id'))))
			faults.push(`${path}: ${name} ${id} is there twice`);
	for (const id of repeated(named(root, 'p').map((node) => attr(node, 'paraId'))))
		faults.push(`${path}: paragraph ${id} is there twice`);
	for (const cell of named(root, 'tc'))
		if ((cell.lastChild as Element | null)?.localName !== 'p')
			faults.push(`${path}: a cell has no paragraph at its end`);
}
function auditShow(file: EditedFile, faults: string[]): void {
	const main = file.doc('ppt/presentation.xml');
	const slides = named(main, 'sldId').filter((node) => node.parentNode?.nodeName === 'p:sldIdLst');
	const ids = slides.map((node) => node.getAttribute('id') ?? undefined);
	const list = [
		...ids,
		...repeated(
			slides.map((node) => attr(node, 'embed') ?? node.getAttribute('r:id') ?? undefined),
		),
	];
	for (const id of repeated(list)) faults.push(`slide ${id} is there twice`);
	const sections = named(main, 'section');
	if (sections.length) {
		const listed = sections.flatMap((node) =>
			named(node, 'sldId').map((own) => own.getAttribute('id')),
		);
		if (listed.join() !== ids.join()) faults.push(`sections have ${listed}, the show has ${ids}`);
	}
	const masters = file.names.filter((name) => /slideMasters\/[^/]+\.xml$/u.test(name));
	const layoutIds = [
		...named(main, 'sldMasterId'),
		...masters.flatMap((name) => named(file.doc(name), 'sldLayoutId')),
	].map((node) => node.getAttribute('id') ?? undefined);
	for (const id of repeated(layoutIds)) faults.push(`layout ${id} is there twice`);
	for (const name of file.names.filter((own) => /slides\/slide\d+\.xml$/u.test(own))) {
		if (file.links(name, 'slideLayout').length !== 1) faults.push(`${name}: not one layout`);
		const shapes = named(file.doc(name), 'cNvPr').map(
			(node) => node.getAttribute('id') ?? undefined,
		);
		for (const id of repeated(shapes)) faults.push(`${name}: shape ${id} is there twice`);
		for (const target of named(file.doc(name), 'spTgt'))
			if (!shapes.includes(target.getAttribute('spid')!))
				faults.push(`${name}: animation of nothing`);
		for (const notes of file.links(name, 'notesSlide'))
			if (!file.links(notes.path, 'slide').some(({ path }) => path === name))
				faults.push(`${notes.path}: notes of another slide than ${name}`);
	}
}

/** Everything wrong with a package that Office would repair or refuse. */
export async function auditPackage(bytes: Uint8Array): Promise<string[]> {
	const faults: string[] = [];
	const file = await EditedFile.open(bytes);
	const { names } = file;
	for (const name of repeated(names.map((own) => own.toLowerCase())))
		faults.push(`${name} is there twice`);
	const types = parseContentTypes(await file.zip.file('[Content_Types].xml')!.async('string'));
	const overrides = named(file.doc('[Content_Types].xml'), 'Override');
	for (const node of overrides)
		if (!names.includes(node.getAttribute('PartName')!.slice(1)))
			faults.push(`${node.getAttribute('PartName')} has a content type but is missing`);
	const reached = new Set<string>();
	const visit = (owner: string) => {
		if (reached.has(owner)) return;
		reached.add(owner);
		const rels = relationshipsPartFor(owner);
		const source = names.includes(rels) ? buildXml(file.doc(rels)) : undefined;
		const links = parseRelationships(source);
		for (const link of links.values()) {
			if (link.mode === 'External') continue;
			const path = resolvePartPath(owner, link.target);
			if (names.includes(path)) visit(path);
			else if (link.target !== 'NULL') faults.push(`${owner}: ${link.id} leads to ${path}`);
		}
		if (!owner.endsWith('.xml')) return;
		for (const element of everyElement(file.doc(owner)))
			for (const own of Array.from(element.attributes)) {
				if (own.name === 'merge-state') faults.push(`${owner}: a mark of the merge is left`);
				if (own.namespaceURI === NS.r && own.value && !links.has(own.value))
					faults.push(`${owner}: ${element.tagName} names ${own.value}, which is missing`);
			}
	};
	visit('');
	for (const name of names)
		if (!name.endsWith('.rels') && name !== '[Content_Types].xml') {
			if (!reached.has(name)) faults.push(`${name} is not named by anything`);
			if (!contentTypeForPart(types, name)) faults.push(`${name} has no content type`);
		}
	for (const name of names)
		if (/^word\/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/u.test(name))
			auditText(name, file, faults);
	if (names.includes('ppt/presentation.xml')) auditShow(file, faults);
	return faults;
}

/** How often each word that a test wrote (`Zq`, a capital letter and a number) is in the parts of a file. */
export async function countMarks(bytes: Uint8Array): Promise<Map<string, number>> {
	const file = await EditedFile.open(bytes);
	const counts = new Map<string, number>();
	for (const name of file.names)
		if (name.endsWith('.xml') && !name.endsWith('].xml'))
			for (const [mark] of file
				.doc(name)
				.documentElement.textContent!.matchAll(/Zq[A-Z][0-9a-z]+/gu))
				counts.set(mark, (counts.get(mark) ?? 0) + 1);
	return counts;
}

/**
 * What a merge lost, doubled or brought back: how often each mark is in the base, both versions and
 * the result. `side` is the version that was taken at every question, if it was one.
 */
export function wrongMarks(
	[base, mine, theirs]: readonly ReadonlyMap<string, number>[],
	found: ReadonlyMap<string, number>,
	side: 'mine' | 'theirs' | undefined,
	isAsked: boolean,
): string[] {
	const wrong: string[] = [];
	const taken = side === 'theirs' ? theirs! : mine!;
	for (const mark of new Set([...base!.keys(), ...mine!.keys(), ...theirs!.keys()])) {
		const counts = [base!, mine!, theirs!].map((own) => own.get(mark) ?? 0);
		const [was, left, right] = counts as [number, number, number];
		const count = found.get(mark) ?? 0;
		if (count > Math.max(left, right)) wrong.push(`${mark} is there ${count} times`);
		if (left && right && !count) wrong.push(`${mark} is lost, both have it`);
		if (!was && !count && (!isAsked || (side && taken.has(mark))))
			wrong.push(`${mark} is lost, it was added`);
		if (was && count && (!isAsked ? !left || !right : side && !taken.has(mark)))
			wrong.push(`${mark} is back, it was removed`);
	}
	return wrong;
}
