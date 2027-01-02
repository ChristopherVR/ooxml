/**
 * A slide layout with its master and theme, as something that can go to another file: how a room
 * knows it (`editor/render/collaboration-layouts-session.ts`), and the text it travels as.
 *
 * It is known by what it says and shows, not by its bytes or part names: a save writes unchanged
 * markup in another form, and two files can hold the same layout under different names. The list of
 * the master's layouts is not part of it, so that a master is one master however many of its
 * layouts a file has. The layout and the master travel apart, as the layouts of a deck mostly share
 * one master.
 *
 * Whoever gets the texts reads them as their own file is read ({@link readLayoutText}). Nothing of
 * what was sent is used: only what comes out of that, if it is what was asked for.
 *
 * @module core/carried/layout-chain
 */
import { resolvePartPath, type Relationship } from '../../../opc/relationships';
import { crc32 } from '../../../opc/zip-archive';
import { buildXml, NS, type XmlDocument, type XmlElement } from '../../../xml/index';
import { isPlainCarriedLink, isShowAction, isShowCommand } from '../core/runtime/acting-content';
import { parseDataUrlToBytes } from '../utils/data-url-utils';
import { digestOf } from './chart-digest';
import { readCarried, writeCarried, type CarriedPart } from './format';
import { PartGatherer, readXmlPart, removeNodes, type PartReader } from './gather';
import { extensionOf, layoutPartKind, plainType, relationshipKind } from './part-kinds';

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const SLIDE_LAYOUT = `${RELATIONSHIPS}/slideLayout`;
export const SLIDE_MASTER = `${RELATIONSHIPS}/slideMaster`;
/** Where the parts are in a text that was sent. */
export const LAYOUT_ROOT = 'layout.xml';
export const MASTER_ROOT = 'master.xml';

/** Pictures included, as base64. No layout that is used for slides comes near it. */
export const MAX_LAYOUT_LENGTH = 12 * 1024 * 1024;
/** Markup of one part, in bytes: reading it holds up the page. */
const MAX_MARKUP = 2 * 1024 * 1024;

/** What tells one layout, and one master with its theme, from every other. */
export interface LayoutIds {
	/** Of the layout on this very master. */
	readonly layout: string;
	readonly master: string;
}

export interface LayoutTexts extends LayoutIds {
	readonly layoutText: string;
	readonly masterText: string;
}

/** The root elements of the parts whose structure is looked at. */
const STRUCTURES: Readonly<Record<string, 'p:sldLayout' | 'p:sldMaster' | 'theme'>> = {
	slideLayout: 'p:sldLayout',
	slideMaster: 'p:sldMaster',
	theme: 'theme',
};

const isXml = (part: string): boolean => extensionOf(part) === 'xml';

/**
 * Reads one layout or one master, without the way from one to the other, and without what would act
 * outside the presentation: nobody gets that from somebody else (`acting-content`).
 */
class LayoutReader implements PartReader {
	constructor(
		private readonly file: PartReader,
		private readonly root: string,
		private readonly isMaster: boolean,
	) {}

	async relationships(part: string): Promise<ReadonlyMap<string, Relationship>> {
		const kept = new Map<string, Relationship>();
		for (const [id, relationship] of await this.file.relationships(part)) {
			const { mode, target } = relationship;
			const type = plainType(relationship.type);
			const kind = relationshipKind(type);
			if (kind === 'slideLayout' || kind === 'slideMaster') continue;
			if (kind === 'theme' && !(this.isMaster && part === this.root)) continue;
			if (mode === 'External' && !isPlainCarriedLink({ id, type, target })) continue;
			kept.set(id, relationship);
		}
		return kept;
	}

	async bytes(part: string): Promise<Uint8Array | undefined> {
		const bytes = await this.file.bytes(part);
		if (!bytes || !isXml(part)) return bytes;
		const document = bytes.length > MAX_MARKUP ? undefined : readXmlPart(bytes)?.document;
		if (!document) return undefined;
		const ids = await this.relationships(part);
		removeElements(document, 'sldLayoutIdLst', () => true);
		removeElements(document, 'timing', (timing) =>
			Array.from(timing.getElementsByTagNameNS(NS.p, 'cmd')).some(
				(command) =>
					!isShowCommand(command.getAttribute('type') ?? '', command.getAttribute('cmd') ?? ''),
			),
		);
		const removed = removeNodes(
			document,
			(id) => !ids.has(id),
			(action) => !isShowAction(action),
		);
		return removed && new TextEncoder().encode(buildXml(document));
	}
}

type Node = XmlElement;

function removeElements(document: XmlDocument, name: string, isOut: (node: Node) => boolean): void {
	for (const node of Array.from(document.getElementsByTagNameNS(NS.p, name)))
		if (isOut(node)) node.parentNode?.removeChild(node);
}

/** What a part says: its markup without the ways of writing it, ids as what they lead to. */
function contentOf(document: XmlDocument, leadsTo: (id: string) => string): string {
	const out: string[] = [];
	const visit = (node: Node): void => {
		const attributes = Array.from(node.attributes)
			.filter(({ name }) => name !== 'xmlns' && !name.startsWith('xmlns:'))
			.map(({ namespaceURI, localName, value }): [string, string] => [
				`${namespaceURI ?? ''} ${localName}`,
				namespaceURI === NS.r && value !== '' ? leadsTo(value) : value,
			])
			.sort(([a], [b]) => (a < b ? -1 : 1));
		out.push(JSON.stringify([node.namespaceURI ?? '', node.localName, attributes]));
		const children = Array.from(node.childNodes);
		const hasElements = children.some(({ nodeType }) => nodeType === 1);
		let text = '';
		const endText = (): void => {
			// Between elements only the way the markup is laid out.
			if (text !== '' && !(hasElements && text.trim() === '')) out.push(JSON.stringify(text));
			text = '';
		};
		for (const child of children) {
			if (child.nodeType === 1) {
				endText();
				visit(child as Node);
			} else if (child.nodeType === 3 || child.nodeType === 4) text += child.nodeValue ?? '';
		}
		endText();
		out.push(']');
	};
	visit(document.documentElement);
	return out.join('\n');
}

/** A digest of `root` and everything below it. */
function identityOf(parts: ReadonlyMap<string, CarriedPart>, root: string, links: Links): string {
	const known = new Map<string, string>();
	const visit = (name: string): string => {
		const done = known.get(name);
		if (done !== undefined) return done;
		// A part that leads back to one above it.
		known.set(name, 'above');
		const { type, data = '', relations = [] } = parts.get(name)!;
		const bytes = parseDataUrlToBytes(`data:;base64,${data}`)?.bytes ?? new Uint8Array();
		const document = isXml(name) ? readXmlPart(bytes)?.document : undefined;
		let content = `${extensionOf(name)} ${bytes.length} ${crc32(bytes)}`;
		if (document) {
			const targets = new Map([
				...relations.map((below): [string, string] => [below.id, visit(below.part)]),
				...links
					.filter(({ from }) => from === name)
					.map(({ id, target }): [string, string] => [id, `to ${target}`]),
			]);
			content = JSON.stringify([
				contentOf(document, (id) => targets.get(id) ?? ''),
				[...targets.values()].sort(),
			]);
		}
		const digest = digestOf(`${relationshipKind(type)}\n${content}`).slice(0, 32);
		known.set(name, digest);
		return digest;
	};
	return visit(root);
}

type Links = PartGatherer['links'];

async function gatherText(
	file: PartReader,
	root: string,
	isMaster: boolean,
	wantsText: boolean,
): Promise<{ id: string; text: string } | undefined> {
	const type = isMaster ? SLIDE_MASTER : SLIDE_LAYOUT;
	const reader = new LayoutReader(file, root, isMaster);
	const gatherer = new PartGatherer(reader, new Map(), MAX_LAYOUT_LENGTH, false, layoutPartKind);
	if (await gatherer.add({ id: 'r', type, part: root })) return undefined;
	const { parts, links } = gatherer;
	const themes = [...parts.values()].filter((part) => relationshipKind(part.type) === 'theme');
	if (themes.length !== (isMaster ? 1 : 0)) return undefined;
	const id = identityOf(parts, root, links);
	if (!wantsText) return { id, text: '' };
	// Names of the file say nothing about the layout.
	const order = [...parts.keys()];
	const nameOf = (part: string): string =>
		part === root
			? isMaster
				? MASTER_ROOT
				: LAYOUT_ROOT
			: `p${order.indexOf(part)}.${extensionOf(part)}`;
	const text = writeCarried(
		{
			v: 1,
			relations: [{ id: 'r', type, part: nameOf(root) }],
			links: links.map((link) => ({ ...link, from: nameOf(link.from!) })),
		},
		[...parts.values()].map((part) => ({
			...part,
			part: nameOf(part.part),
			...(part.relations && {
				relations: part.relations.map((below) => ({ ...below, part: nameOf(below.part) })),
			}),
		})),
	);
	return { id, text };
}

const onMaster = (layout: string, master: string): string =>
	digestOf(`${layout}\n${master}`).slice(0, 32);

/** The master of a layout; `undefined` when the layout does not name exactly one. */
export async function masterPartOf(file: PartReader, layout: string): Promise<string | undefined> {
	const masters = [...(await file.relationships(layout)).values()].filter(
		({ type, mode }) => mode !== 'External' && relationshipKind(type) === 'slideMaster',
	);
	return masters.length === 1 ? resolvePartPath(layout, masters[0]!.target) : undefined;
}

/** What tells the master `part` of `file` from others; `undefined` when it cannot go elsewhere. */
export const masterId = async (file: PartReader, part: string): Promise<string | undefined> =>
	(await gatherText(file, part, true, false))?.id;

/** The same for a layout on a master with the id `master`. */
export async function layoutId(
	file: PartReader,
	part: string,
	master: string,
): Promise<string | undefined> {
	const read = await gatherText(file, part, false, false);
	return read && onMaster(read.id, master);
}

/** The layout `part` of `file` with its master; `undefined` when it cannot go elsewhere. */
export async function layoutTexts(
	file: PartReader,
	part: string,
): Promise<LayoutTexts | undefined> {
	const masterPart = await masterPartOf(file, part);
	const master = masterPart && (await gatherText(file, masterPart, true, true));
	const layout = master && (await gatherText(file, part, false, true));
	return layout
		? {
				layout: onMaster(layout.id, master.id),
				master: master.id,
				layoutText: layout.text,
				masterText: master.text,
			}
		: undefined;
}

/** The parts of a text that was sent, as a file. */
class TextFile implements PartReader {
	constructor(private readonly text: NonNullable<ReturnType<typeof readCarried>>) {}

	async relationships(part: string): Promise<ReadonlyMap<string, Relationship>> {
		const all = new Map<string, Relationship>();
		for (const { id, type, part: target } of this.text.parts.get(part)?.relations ?? [])
			all.set(id, { id, type, target: `/${target}`, mode: 'Internal' });
		for (const { from, id, type, target } of this.text.header.links)
			if (from === part) all.set(id, { id, type, target, mode: 'External' });
		return all;
	}

	async bytes(part: string): Promise<Uint8Array | undefined> {
		const { data } = this.text.parts.get(part) ?? {};
		return data === undefined ? undefined : parseDataUrlToBytes(`data:;base64,${data}`)?.bytes;
	}
}

/** Whether a file with these parts can be opened: a fault in one of them is one in the whole file. */
async function isSound(text: string): Promise<boolean> {
	const parts = [...(readCarried(text)?.parts.values() ?? [])];
	const { hasStructure } = await import('./layout-structure');
	return parts.every(({ type, data = '' }) => {
		const root = STRUCTURES[relationshipKind(type)];
		const bytes = root && parseDataUrlToBytes(`data:;base64,${data}`)?.bytes;
		const document = bytes && readXmlPart(bytes)?.document;
		return !root || (document !== undefined && hasStructure(document, root));
	});
}

/**
 * `text`, sent as the master `id`, read again; `undefined` when it is not that one, or nothing a
 * file can have.
 */
export async function readMasterText(text: string, id: string): Promise<string | undefined> {
	const read = readCarried(text);
	const own = read && (await gatherText(new TextFile(read), MASTER_ROOT, true, true));
	return own?.id === id && (await isSound(own.text)) ? own.text : undefined;
}

/** The same for a text sent as the layout `ids.layout`. */
export async function readLayoutText(text: string, ids: LayoutIds): Promise<string | undefined> {
	const read = readCarried(text);
	const own = read && (await gatherText(new TextFile(read), LAYOUT_ROOT, false, true));
	const isIt = own && onMaster(own.id, ids.master) === ids.layout;
	return isIt && (await isSound(own.text)) ? own.text : undefined;
}
