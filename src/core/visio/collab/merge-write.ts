// Writes the merged entries as a package: the reverse of merge-read.ts.
import JSZip from 'jszip';
import { contentsXml } from './compose';
import {
	type Value,
	isMaster,
	isScope,
	isShapeNode,
	keyOf,
	refIn,
	scopeOf,
	valueIn,
} from './merge-model';
import { type Nodes, inOrder, nodesOf, numbersOf } from './merge-numbers';
import { fillNames, separateNames } from './merge-names';
import { type PartStore, targetsIn } from './merge-parts';
import type { Version } from './merge-read';
import { PartLinks, PartWriter } from './merge-write-parts';
import { writeDocument } from './merge-write-document';
import {
	CONTENT_TYPES,
	MASTERS_CONTENT_TYPE,
	MASTERS_TYPE,
	MASTER_CONTENT_TYPE,
	MASTER_TYPE,
	PAGE_CONTENT_TYPE,
	PAGE_TYPE,
	REL_NS,
	dirName,
	relativeTarget,
} from './package';
import { type PieceEntry, buildShape } from './pieces';
import { resolveShapes, setAttr } from './read-shapes';
import { attrOf, openOf } from './scan';
import type { ConnectEntry, ShapeEntry } from './schema';
import { svgRelationshipId } from '../svg-original';

const PAGES_TYPE = 'http://schemas.microsoft.com/visio/2010/relationships/pages';
const PAGES_CONTENT_TYPE = 'application/vnd.ms-visio.pages+xml';

/** `xml` with the namespaces that the same element declares in other versions. */
export function withNamespaces(xml: string, others: readonly (string | undefined)[]): string {
	const start = xml.search(/<[^?!]/);
	if (start < 0) return xml;
	let open = openOf(xml.slice(start));
	const length = open.length;
	for (const other of others) {
		const from = other?.search(/<[^?!]/) ?? -1;
		if (from < 0) continue;
		for (const [declaration, name] of openOf(other!.slice(from)).matchAll(
			/\s(xmlns:[\w.-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g,
		))
			if (!new RegExp(String.raw`\s${name}\s*=`).test(open)) {
				const end = open.endsWith('/>') ? '/>' : '>';
				open = open.slice(0, -end.length).trimEnd() + declaration + end;
			}
	}
	return xml.slice(0, start) + open + xml.slice(start + length);
}

export class DrawingWriter {
	readonly nodes: Nodes;
	readonly ids: Map<string, string>;
	readonly parts: PartWriter;
	readonly #byScope = new Map<string, string[]>();
	/** The names that pages and masters have in the end. */
	readonly #names: ReturnType<typeof separateNames>;
	/** Number of each layer row, by the entry of the row. */
	readonly #layers = new Map<string, string>();

	constructor(
		entries: Map<string, Value>,
		/** The stored version first, then the one on this device, then the opened file. */
		readonly versions: readonly [Version, Version, Version],
		store: PartStore,
	) {
		this.nodes = nodesOf(entries);
		this.#names = separateNames(this.nodes, versions);
		this.ids = numbersOf(this.nodes);
		this.parts = new PartWriter(store, versions);
		for (const node of this.nodes.keys()) {
			if (!isShapeNode(node)) continue;
			const list = this.#byScope.get(scopeOf(node)) ?? [];
			list.push(node);
			this.#byScope.set(scopeOf(node), list);
		}
	}

	/** The number a reference stands for, or none when what it names is gone. */
	number(target: string | undefined): string | undefined {
		return target === undefined ? undefined : this.ids.get(target);
	}

	/** The shapes on a page or in a master, in no order. */
	shapesOf(scope: string): readonly string[] {
		return this.#byScope.get(scope) ?? [];
	}

	/** An opening tag from the attributes under `prefix`, with `ID` when the node has a number. */
	tag(node: string, prefix = ''): string {
		const paths = this.nodes.get(node)!;
		const attributes: [string, string][] = [];
		const id = prefix ? undefined : this.ids.get(node);
		if (id !== undefined) attributes.push(['ID', id]);
		for (const [path, value] of paths) {
			if (!path.startsWith(`${prefix}@`)) continue;
			const name = path.slice(prefix.length + 1);
			if (name === 'Name') {
				attributes.push(...(JSON.parse(String(value)) as [string, string][]));
				continue;
			}
			const target = refIn(value);
			const text = target === undefined ? String(value) : this.number(target);
			if (text !== undefined) attributes.push([name, text]);
		}
		const back = prefix ? undefined : this.number(refIn(paths.get('#back')));
		if (back !== undefined) attributes.push(['BackPage', back]);
		const list = attributes.map(([name, value]) => ` ${name}="${value}"`).join('');
		return `<${String(paths.get(`${prefix}#tag`))}${list}>`;
	}

	/** Text with its references as numbers and its relationships as ids. */
	text(xml: string, links?: PartLinks): string {
		let text = xml;
		if (text.includes('RefBy'))
			text = text.replace(/<(?:\w+:)?RefBy\b[^>]*\/>/g, (tag) => {
				const target = refIn(attrOf(tag, 'ID'));
				if (target === undefined) return tag;
				const id = this.number(target);
				return id === undefined ? '' : setAttr(tag, 'ID', id);
			});
		text = fillNames(text, this.#names);
		return links ? links.fill(text) : text;
	}

	/** The pieces of a sheet under `prefix`, ready for `buildShape`. */
	pieces(node: string, prefix = ''): Map<string, PieceEntry> {
		const out = new Map<string, PieceEntry>();
		for (const [path, value] of this.nodes.get(node)!)
			if (typeof value === 'object' && /^[csx]\//.test(path.slice(prefix.length)))
				if (path.startsWith(prefix)) out.set(path.slice(prefix.length), value);
		return out;
	}

	sheet(node: string, prefix: string, links?: PartLinks): string {
		if (!this.nodes.get(node)?.has(`${prefix}#tag`)) return '';
		const pieces = this.pieces(node, prefix);
		const rows = [...pieces]
			.filter(([path]) => /^s\/Layer\/r\/[^/]+$/.test(path))
			.sort((a, b) => a[1].pos - b[1].pos || (a[0] < b[0] ? -1 : 1));
		for (const [index, [path, row]] of rows.entries()) {
			this.#layers.set(keyOf(node, path), String(index));
			pieces.set(path, { ...row, open: setAttr(row.open ?? '', 'IX', String(index)) });
		}
		return this.text(buildShape(this.tag(node, prefix), pieces, ''), links);
	}

	/** The shapes of a page or master, and what the part around them needs. */
	#shapes(scope: string, links: PartLinks) {
		const shapes = new Map<string, ShapeEntry>();
		const cells = new Map<string, Map<string, PieceEntry>>();
		const connects: { entry: ConnectEntry; from: string; to: string }[] = [];
		const masters = new Set<string>();
		const glue = (node: string, paths: ReadonlyMap<string, Value>): void => {
			for (const [path, value] of paths) {
				if (!path.startsWith('glue/')) continue;
				const entry = JSON.parse(String(value)) as ConnectEntry;
				const to = entry.tk ? this.number(`${scope}/${entry.tk}`) : entry.ti;
				const from = entry.fk ? this.number(node) : entry.fi;
				if (from !== undefined && to !== undefined) connects.push({ entry, from, to });
			}
		};
		glue(scope, this.nodes.get(scope)!);
		const list = this.shapesOf(scope);
		for (const node of inOrder(this.nodes, list)) {
			const paths = this.nodes.get(node)!;
			const key = node.slice(scope.length + 1);
			const parent = refIn(paths.get('#parent'));
			if (parent !== undefined && !this.nodes.has(parent))
				throw new Error('A group of the merged drawing is missing.');
			const master = refIn(paths.get('@Master'));
			if (master !== undefined && this.nodes.has(master)) masters.add(master);
			shapes.set(key, {
				pos: Number(paths.get('#pos') ?? 0),
				...(parent === undefined ? {} : { parent: parent.slice(scope.length + 1) }),
				open: this.tag(node),
			});
			const pieces = this.pieces(node);
			const layers = pieces.get('c/LayerMember');
			if (layers?.xml) pieces.set('c/LayerMember', { ...layers, xml: this.#member(scope, layers) });
			cells.set(key, pieces);
			glue(node, paths);
		}
		const resolved = resolveShapes({
			scope,
			shapes,
			cells,
			renum: new Map(),
			masterRemap: new Map(),
		});
		if (resolved.shapes.length !== list.length)
			throw new Error('A shape of the merged drawing would be lost.');
		return { xml: this.text(resolved.xml, links), count: list.length, connects, masters };
	}
	#member(scope: string, cell: PieceEntry): string {
		const members = (valueIn(cell) ?? '').split(';').flatMap((member) => {
			const row = refIn(member);
			if (row === undefined) return [member];
			return this.#layers.get(keyOf(scope, `sheet/s/Layer/r/${row}`)) ?? [];
		});
		return setAttr(cell.xml!, 'V', members.join(';'));
	}

	/** Writes the pages, or the masters, with the list that names them. */
	list(kind: 'Page' | 'Master', listPath: string, frame: { open: string; close: string }): void {
		const nodes = inOrder(
			this.nodes,
			[...this.nodes.keys()].filter(
				(node) => isScope(node) && isMaster(node) === (kind === 'Master'),
			),
		);
		const links = new PartLinks(listPath, this.parts);
		const type = kind === 'Page' ? PAGE_TYPE : MASTER_TYPE;
		const items: string[] = [];
		for (const scope of nodes) {
			const path = this.#scopePath(scope, listPath);
			const id = links.add(type, relativeTarget(dirName(listPath), path));
			const sheet = this.sheet(scope, 'sheet/', links);
			const others = [...this.nodes.get(scope)!]
				.filter(([name]) => name.startsWith('x/'))
				.map(([, value]) => (value as PieceEntry).xml ?? '')
				.join('');
			items.push(
				`${this.tag(scope)}${sheet}${this.text(others, links)}<Rel xmlns:r="${REL_NS}" r:id="${id}"/></${kind}>`,
			);
		}
		this.parts.put(
			listPath,
			frame.open + items.join('') + frame.close,
			this.parts.typeOf(listPath) ?? (kind === 'Page' ? PAGES_CONTENT_TYPE : MASTERS_CONTENT_TYPE),
		);
		links.write();
	}

	readonly #paths = new Map<string, string>();
	/** The name of a page or master part: that of the stored version, or a free one. */
	#scopePath(scope: string, listPath: string): string {
		const known = this.#paths.get(scope);
		if (known !== undefined) return known;
		const key = scope.replace(/^m~/, '');
		const own = this.versions
			.map(({ snapshot }) =>
				(isMaster(scope) ? snapshot.masters : snapshot.pages).find((item) => item.key === key),
			)
			.find((item) => item)?.path;
		const stem = isMaster(scope) ? 'master' : 'page';
		const path = this.parts.reserve(own ?? `${dirName(listPath)}/${stem}1.xml`);
		this.#paths.set(scope, path);
		return path;
	}

	contents(scope: string, listPath: string): void {
		const path = this.#scopePath(scope, listPath);
		const links = new PartLinks(path, this.parts);
		const paths = this.nodes.get(scope)!;
		for (const [name, value] of paths) {
			if (!name.startsWith('rel/')) continue;
			const id = links.fill(name.slice(4));
			for (const svg of targetsIn(String(value))) links.id(svg, svgRelationshipId(id));
		}
		const { xml, count, connects, masters } = this.#shapes(scope, links);
		const shells = this.versions.map(({ entries }) => entries.get(keyOf(scope, '#shell')));
		const root = isMaster(scope) ? 'MasterContents' : 'PageContents';
		const shell = withNamespaces(
			String(paths.get('#shell')),
			shells.map((other) => (other === undefined ? undefined : String(other))),
		);
		for (const master of masters) {
			const to = this.#scopePath(master, this.mastersPath ?? listPath);
			links.add(MASTER_TYPE, relativeTarget(dirName(path), to));
		}
		this.parts.put(
			path,
			links.fill(contentsXml(shell, root, xml, count > 0, connects)),
			isMaster(scope) ? MASTER_CONTENT_TYPE : PAGE_CONTENT_TYPE,
		);
		links.write();
	}
	get mastersPath(): string | undefined {
		return this.versions.map(({ layout }) => layout.mastersPath).find((path) => path !== undefined);
	}

	write(): void {
		const [stored] = this.versions;
		const { documentPath, pagesPath } = stored.layout;
		const { mastersPath } = this;
		for (const path of [CONTENT_TYPES, documentPath, pagesPath, mastersPath])
			if (path !== undefined) this.parts.reserve(path);
		const scopes = [...this.nodes.keys()].filter(isScope);
		// Names of pages and masters first: other parts make way.
		for (const own of [true, false])
			for (const scope of scopes)
				if (/mine\./.test(scope) !== own)
					this.#scopePath(scope, isMaster(scope) ? mastersPath! : pagesPath);
		const frames = (pick: (version: Version) => string | undefined): string =>
			withNamespaces(
				this.versions.map(pick).find((text) => text !== undefined) ?? '',
				this.versions.map(pick),
			);
		this.list('Page', pagesPath, {
			open: frames(({ snapshot }) => snapshot.pagesOpen),
			close: stored.snapshot.pagesClose,
		});
		const links = new PartLinks(documentPath, this.parts);
		links.add(PAGES_TYPE, relativeTarget(dirName(documentPath), pagesPath));
		if (mastersPath !== undefined) {
			this.list('Master', mastersPath, {
				open: frames(({ snapshot }) => snapshot.mastersOpen),
				close:
					this.versions.map(({ snapshot }) => snapshot.mastersClose).find((text) => text) ??
					'</Masters>',
			});
			links.add(MASTERS_TYPE, relativeTarget(dirName(documentPath), mastersPath));
		}
		for (const scope of scopes) this.contents(scope, isMaster(scope) ? mastersPath! : pagesPath);
		writeDocument(this, links);
		links.write();
		this.parts.writeTypes();
	}

	async bytes(): Promise<Uint8Array> {
		const zip = new JSZip();
		const { files } = this.parts;
		zip.file(CONTENT_TYPES, files.get(CONTENT_TYPES)!);
		for (const [path, data] of files) if (path !== CONTENT_TYPES) zip.file(path, data);
		return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
	}
}
