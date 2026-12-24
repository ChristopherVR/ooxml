// Turns pages, masters, shapes and sheets of one version into the entries that a merge compares
// (merge-model.ts).
import { masterScope } from './baseline';
import type { DrawingKeys } from './keys';
import { stableLayers } from './merge-layers';
import {
	type Entries,
	type Side,
	type Value,
	attributesOf,
	keyOf,
	presenceOf,
	refTo,
	valueIn,
} from './merge-model';
import { type Links, NO_LINKS, type PartReader, relToken, trailingNumber } from './merge-parts';
import type { Version } from './merge-read';
import { MASTER_TYPE } from './package';
import { type Piece, splitShape } from './pieces';
import { setAttr } from './read-shapes';
import { attrOf, openOf, scanContainer } from './scan';
import { CONNECTS_MARK, REL_MARK, SHAPES_MARK } from './schema';
import type { DrawingSnapshot, Layout, PageSnapshot, ShapeSnapshot } from './snapshot';
import { groupPositions } from './write-shapes';

const kindOf = (node: string): string =>
	node.startsWith('style:') ? 'style' : node.startsWith('m~') ? 'master' : 'page';

const NAMES = ['Name', 'NameU', 'IsCustomName', 'IsCustomNameU'];
/** The attributes that name a style. */
const STYLE_ATTRIBUTES = [
	'LineStyle',
	'FillStyle',
	'TextStyle',
	'DefaultLineStyle',
	'DefaultFillStyle',
	'DefaultTextStyle',
	'DefaultGuideStyle',
];

const LISTS = [
	new RegExp(`(?<=<(?:Page|Master)Contents\\b[^>]*>)<Shapes>${SHAPES_MARK}</Shapes>`),
	new RegExp(`<Connects>${CONNECTS_MARK}</Connects>(?=</(?:Page|Master)Contents>\\s*$)`),
];
/** `shell` without the lists where they are put anyway: having the first or no entry is no change. */
const withoutLists = (shell: string): string =>
	LISTS.reduce((text, list) => text.replace(list, ''), shell);

export class VersionReader {
	readonly entries: Entries = new Map();
	readonly names = new Map<string, string>();
	readonly styles = new Map<string, string>();
	readonly layers = new Map<string, Map<string, string>>();
	readonly frames = new Map<string, string>();
	readonly known = new Map<string, string>();
	/** Old and new names of what was added here under a name that the other version gave as well. */
	readonly #renamed = new Map<string, string>();
	readonly #renamedNodes = new Set<string>();
	readonly #styleNodes = new Map<string, string>();
	readonly #masters: ReadonlyMap<string, string>;

	constructor(
		readonly side: Side,
		readonly snapshot: DrawingSnapshot,
		readonly keys: DrawingKeys,
		readonly layout: Layout,
		readonly parts: PartReader,
		readonly base: Version | undefined,
		readonly other: Version | undefined,
	) {
		this.#masters = new Map(snapshot.masters.map(({ id, key }) => [id, masterScope(key)]));
	}

	set(node: string, path: string, value: Value): void {
		this.entries.set(keyOf(node, path), value);
	}

	/** The node of the style numbered `id`. */
	style(id: string): string | undefined {
		return this.#styleNodes.get(id);
	}
	/** Notes a style: the file's own, one that both added alike, or a new one. */
	addStyle(id: string, text: string): string {
		const own = `style:s${id}`;
		const isKnown = !this.base || this.base.entries.has(presenceOf(own));
		let node = isKnown && !this.#isOtherStyle(own, text) ? own : undefined;
		node ??= [...(this.other?.styles ?? [])].find(([, added]) => added === text)?.[0];
		node ??= `style:${this.side}.${id}`;
		if (node !== own) this.styles.set(node, text);
		this.#styleNodes.set(id, node);
		return node;
	}

	/** Whether a style has the number that the style at `node` had: a given universal name stays. */
	#isOtherStyle(node: string, text: string): boolean {
		const known = this.base?.entries.get(keyOf(node, '@Name'));
		if (typeof known !== 'string') return false;
		const was = new Map(JSON.parse(known) as [string, string][]);
		if (!['1', 'true'].includes(was.get('IsCustomNameU') ?? '')) return false;
		const name = attributesOf(openOf(text)).find(([key]) => key === 'NameU')?.[1];
		return name !== undefined && was.has('NameU') && name !== was.get('NameU');
	}

	/** Reads names first: a formula or a link can name a page that is renamed here. */
	reserve(node: string, open: string): void {
		const name = attrOf(open, 'Name') ?? attrOf(open, 'NameU');
		if (name === undefined) return;
		const isNew = this.base && !this.base.entries.has(presenceOf(node));
		const kind = kindOf(node);
		const isTaken = (wanted: string) =>
			[...(this.other?.names ?? []), ...this.names].some(
				([by, given]) => by !== node && kindOf(by) === kind && given === wanted,
			);
		let next = name;
		if (isNew && this.other && isTaken(name)) {
			const number = trailingNumber(name);
			let n = number ? Number(number) : 1;
			const start = number ? name.slice(0, -number.length) : `${name}.`;
			do next = `${start}${++n}`;
			while (isTaken(next));
			this.#renamed.set(name, next);
			this.#renamedNodes.add(node);
		}
		this.names.set(node, next);
	}

	/** Text of a cell or another element, with numbers and names replaced by what they mean. */
	text(xml: string, scope: string, links: Links): string {
		let text = this.parts.inline(xml, links);
		if (text.includes('RefBy'))
			text = text.replace(/<(?:\w+:)?RefBy\b[^>]*>/g, (tag) => {
				const id = attrOf(tag, 'ID');
				if (id === undefined) return tag;
				const kind = attrOf(tag, 'T');
				const page = kind === 'Page' ? this.keys.findPage(id) : undefined;
				const shape = kind === 'Shape' ? this.keys.findShape(scope, id) : undefined;
				const node = page ?? (shape === undefined ? undefined : `${scope}/${shape}`);
				return node === undefined ? tag : setAttr(tag, 'ID', refTo(node));
			});
		for (const [name, next] of this.#renamed) {
			text = text.replaceAll(`Pages[${name}]`, `Pages[${next}]`);
			text = text.replaceAll(`Masters[${name}]`, `Masters[${next}]`);
		}
		return text;
	}

	/** The attributes of an element. Its names are one entry: they change together. */
	attributes(node: string, prefix: string, tag: string, refs?: (n: string, v: string) => string) {
		this.set(node, `${prefix}#tag`, /^<([^\s/>]+)/.exec(tag)![1]!);
		const names: [string, string][] = [];
		for (const [name, value] of attributesOf(tag)) {
			if (name === 'ID' || name === 'BackPage') continue;
			if (NAMES.includes(name)) {
				const isName = name === 'Name' || name === 'NameU';
				const isRenamed = isName && !prefix && this.#renamedNodes.has(node);
				names.push([name, (isRenamed && this.#renamed.get(value)) || value]);
				continue;
			}
			const style = STYLE_ATTRIBUTES.includes(name) ? this.style(value) : undefined;
			this.set(node, `${prefix}@${name}`, style ? refTo(style) : (refs?.(name, value) ?? value));
		}
		if (names.length) this.set(node, `${prefix}@Name`, JSON.stringify(names));
	}

	/** The pieces of a sheet or shape, in their places among those of the opened file. */
	pieces(
		node: string,
		prefix: string,
		pieces: readonly Piece[],
		scope: string,
		links: Links,
	): void {
		const before = (path: string): number | undefined => {
			const value = this.base?.entries.get(keyOf(node, prefix + path));
			return typeof value === 'object' ? value.pos : undefined;
		};
		const places = groupPositions(
			pieces.map((piece) => ({ key: piece.path, group: piece.parent })),
			before,
			before,
		);
		for (const { path, kind, text, refs } of pieces) {
			let xml = this.text(text, scope, links);
			if (path === 'c/LayerMember') xml = this.#layerMembers(xml, scope);
			if (/^s\/Hyperlink\/.*\/c\/SubAddress$/.test(path)) xml = this.#linkedPage(xml);
			this.set(node, prefix + path, {
				pos: places.get(path)!,
				...(kind === 'leaf' ? { xml } : { open: xml }),
				...(refs?.length ? { r: refs } : {}),
			});
		}
	}
	#linkedPage(xml: string): string {
		const [page, ...rest] = (attrOf(openOf(xml), 'V') ?? '').split('/');
		const next = this.#renamed.get(page!);
		return next === undefined ? xml : setAttr(xml, 'V', [next, ...rest].join('/'));
	}
	/** Layers by row (see merge-layers.ts) instead of by number. */
	#layerMembers(xml: string, scope: string): string {
		const rows = this.#rows.get(scope);
		const value = attrOf(openOf(xml), 'V');
		if (!value || !rows) return xml;
		const members = value.split(';').map((index) => {
			const row = rows.get(index.trim());
			return row === undefined ? index : refTo(row);
		});
		return setAttr(xml, 'V', members.join(';'));
	}
	readonly #rows = new Map<string, Map<string, string>>();

	/** The pieces of a page's sheet with its layers by row instead of by number. */
	#layerRows(scope: string, prefix: string, pieces: readonly Piece[]): Piece[] {
		const known = new Map<string, string>();
		const start = keyOf(scope, `${prefix}s/Layer/r/`);
		for (const [key, value] of this.base?.entries ?? [])
			if (key.startsWith(start) && key.endsWith('/c/Name'))
				known.set(key.slice(start.length, -'/c/Name'.length), valueIn(value) ?? '');
		const layers = stableLayers(
			this.side,
			pieces,
			this.base && known,
			this.other?.layers.get(scope),
		);
		this.layers.set(scope, layers.added);
		this.#rows.set(scope, layers.rows);
		return layers.pieces;
	}

	sheet(node: string, prefix: string, xml: string, name: string, links: Links = NO_LINKS): void {
		const split = splitShape(xml, name);
		if (!split) throw new Error(`A ${name} cannot be read.`);
		this.attributes(node, prefix, split.open);
		const pieces = prefix ? this.#layerRows(node, prefix, split.pieces) : split.pieces;
		this.pieces(node, prefix, pieces, node, links);
	}

	/** A page or a master: its element in the list, its part and its shapes. */
	scope(
		scope: string,
		item: Pick<PageSnapshot, 'id' | 'xml' | 'rels' | 'path' | 'connects'> & {
			back?: string;
			shell: string;
			shapes: readonly ShapeSnapshot[];
		},
		name: 'Page' | 'Master',
	): void {
		const rels = this.parts.targets(item.path, item.rels ?? '');
		const links: Links = { rels, used: new Set() };
		const box = scanContainer(item.xml.replace(REL_MARK, ''), name)!;
		const xml = item.xml.replace(REL_MARK, '');
		this.set(scope, '#id', item.id);
		this.attributes(scope, '', xml.slice(box.start, box.openEnd));
		if (item.back !== undefined) this.set(scope, '#back', refTo(item.back));
		const counts = new Map<string, number>();
		for (const child of box.children) {
			const text = xml.slice(child.start, child.end);
			if (child.name === 'PageSheet') {
				this.sheet(scope, 'sheet/', text, 'PageSheet');
				continue;
			}
			const n = counts.get(child.name) ?? 0;
			counts.set(child.name, n + 1);
			this.set(scope, `x/${child.name}#${n}`, { pos: n, xml: text });
		}
		this.#shapes(scope, item, links);
		this.set(scope, '#shell', this.parts.inline(withoutLists(item.shell), links));
		// What no element names. The masters that shapes use are related when the part is written.
		for (const rel of rels)
			if (!links.used.has(rel.id) && rel.type !== MASTER_TYPE)
				this.set(scope, `rel/${relToken(rel)}`, rel.id);
	}

	#shapes(
		scope: string,
		item: { shapes: readonly ShapeSnapshot[]; connects: PageSnapshot['connects'] },
		links: Links,
	): void {
		const { shapes, connects } = item;
		const parentIn = (key: string): string | undefined =>
			this.base?.entries.get(keyOf(`${scope}/${key}`, '#parent')) as string | undefined;
		const parents = new Map(shapes.map((shape) => [shape.key, shape.parent]));
		const before = (key: string): number | undefined => {
			const parent = parents.get(key);
			const same =
				parentIn(key) === (parent === undefined ? undefined : refTo(`${scope}/${parent}`));
			const pos = same ? this.base?.entries.get(keyOf(`${scope}/${key}`, '#pos')) : undefined;
			return typeof pos === 'number' ? pos : undefined;
		};
		const places = groupPositions(
			shapes.map(({ key, parent }) => ({ key, group: parent ?? '' })),
			before,
			before,
		);
		const masters = new Map<string, string>();
		for (const { key, id, parent, open, pieces } of shapes) {
			const node = `${scope}/${key}`;
			const own = attrOf(open, 'Master');
			const master =
				(own === undefined ? undefined : this.masterNode(own)) ??
				(parent === undefined ? undefined : masters.get(parent));
			if (master !== undefined) masters.set(key, master);
			this.set(node, '#id', id);
			this.set(node, '#pos', places.get(key)!);
			if (parent !== undefined) this.set(node, '#parent', refTo(`${scope}/${parent}`));
			this.attributes(node, '', open, (name, value) => {
				if (name === 'Master' && master !== undefined) return refTo(master);
				const shape =
					name === 'MasterShape' && master !== undefined
						? this.keys.findShape(master, value)
						: undefined;
				return shape === undefined ? value : refTo(`${master}/${shape}`);
			});
			this.pieces(node, '', pieces, scope, links);
		}
		for (const { key, entry } of connects) {
			const node = entry.fk ? `${scope}/${entry.fk}` : scope;
			this.set(node, `glue/${key.slice(scope.length + 1)}`, JSON.stringify(entry));
		}
	}

	masterNode(id: string): string | undefined {
		return this.#masters.get(id);
	}
}
