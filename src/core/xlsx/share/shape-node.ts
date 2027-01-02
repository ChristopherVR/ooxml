// A shape, connector or group of a sheet as plain data and back. The transform is that of the model,
// the rest is a tree of the markup a save would write (`shape-tree.ts`); the pictures and charts of
// a group travel as those of a sheet do.
import { parseXml, NS, elements, type XmlElement } from '../../xml/index';
import type { ChartObject, ImageObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { pairGroupChildren } from '../edit/group-tree';
import { readShapeNode } from '../read/shape';
import { equationShapeBranches } from '../shape-equations';
import { nativeShapeXml, transform } from '../write/native-shape';
import { hasOnly, isNumber, isRecord } from './checks';
import { isXmlText } from './shape-grammar';
import { equationXml, find, isTree, treeOf, treeXml, type Tree } from './shape-tree';

/** How a picture or chart of a group is written to a room and read from it. */
export interface MemberCodec<T> {
	encode: (item: T) => unknown;
	decode: (raw: unknown) => T | undefined;
}

export interface ShapeCodecs {
	image: MemberCodec<ImageObject>;
	chart: MemberCodec<ChartObject>;
	hashOfPart: (partName: string, contentType: string) => string | undefined;
	partOfHash: (h: unknown) => { partName: string; contentType: string } | undefined;
}

export type Frame = [x: number, y: number, width: number, height: number];

export interface SharedNode {
	/** The element, without its transform and, for a group, without its children. */
	t?: Tree;
	/** The shape shown where Office Math is not. */
	b?: Tree;
	/** A picture or chart of a group, with its name, alt text and whether it is hidden. */
	m?: unknown;
	n?: string;
	s?: string;
	x?: true;
	f: Frame;
	r?: number;
	/** `h`, `v` or `hv`. */
	v?: string;
	/** A group: the space its children are placed in, and the children. */
	c?: Frame;
	g?: SharedNode[];
}

const MAX_DEPTH = 32;
const TAGS = { shape: 'sp', connector: 'cxnSp', group: 'grpSp' } as const;

const frameOf = ({ x, y, width, height }: ShapeNode['frame']): Frame => [x, y, width, height];
const toFrame = ([x, y, width, height]: Frame): ShapeNode['frame'] => ({ x, y, width, height });

export const placeOf = (
	node: Pick<ShapeNode, 'frame' | 'rotation' | 'flipH' | 'flipV'>,
): SharedNode => ({
	f: frameOf(node.frame),
	...(node.rotation && { r: node.rotation }),
	...((node.flipH || node.flipV) && { v: `${node.flipH ? 'h' : ''}${node.flipV ? 'v' : ''}` }),
});

const inRoot = (xml: string): XmlElement | undefined =>
	elements(
		parseXml(`<root xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">${xml}</root>`)
			.documentElement,
	)[0];

/**
 * `node` as data; undefined when something it needs cannot travel. `element` is its markup when the
 * file or the group it is in has it.
 */
export function encodeNode(
	node: ShapeNode,
	codecs: ShapeCodecs,
	element?: XmlElement,
	depth = 0,
): SharedNode | undefined {
	if (depth > MAX_DEPTH) return undefined;
	const out = placeOf(node);
	if (node.kind === 'picture' || node.kind === 'graphicFrame') {
		const { member } = node;
		const m =
			member?.kind === 'image'
				? codecs.image.encode(member)
				: member && codecs.chart.encode(member);
		if (m === undefined) return undefined;
		return {
			...out,
			m,
			...(node.name !== undefined && { n: node.name }),
			...(node.description !== undefined && { s: node.description }),
			...(node.hidden && { x: true }),
		};
	}
	const group = node.kind === 'group';
	const own = element ?? inRoot(nativeShapeXml(group ? { ...node, children: [] } : node, () => 1));
	const branches = own && equationShapeBranches(own);
	const shape = branches?.shape ?? own;
	if (!shape || shape.namespaceURI !== NS.xdr || shape.localName !== TAGS[node.kind])
		return undefined;
	const { fillPicture } = node;
	const picture = () =>
		fillPicture && codecs.hashOfPart(fillPicture.partName, fillPicture.contentType);
	const tag = TAGS[node.kind];
	out.t = treeOf(shape, tag, picture);
	if (!isTree(out.t, tag)) return undefined;
	if (branches) {
		// Without the shape for other readers, a save here could not write the equation again.
		if (!branches.fallback) return undefined;
		out.b = treeOf(branches.fallback, tag, picture);
		if (!isTree(out.b, tag)) return undefined;
	}
	if (!group) return out;
	if (node.childFrame) out.c = frameOf(node.childFrame);
	const children = node.children ?? [];
	const pairs = element
		? pairGroupChildren(element, children)
		: children.map((child) => ({ node: child, element: undefined }));
	if (!pairs) return undefined;
	out.g = [];
	for (const pair of pairs) {
		const child = encodeNode(pair.node, codecs, pair.element, depth + 1);
		if (!child) return undefined;
		out.g.push(child);
	}
	return out;
}

const LIMIT = 1e12;
const isFrame = (raw: unknown): boolean =>
	Array.isArray(raw) && raw.length === 4 && raw.every((n) => isNumber(n, -LIMIT, LIMIT));
const isLabel = (raw: unknown): boolean => isXmlText(raw, 32_767);

/** The checks of what `placeOf` gives. */
export const PLACE = {
	f: isFrame,
	r: (v: unknown) => isNumber(v, -36_000, 36_000),
	v: (v: unknown) => v === 'h' || v === 'v' || v === 'hv',
};

/** Whether `raw` is a shape as `encodeNode` makes it. */
export function isSharedNode(raw: unknown, depth = 0): raw is SharedNode {
	if (depth > MAX_DEPTH || !isRecord(raw) || !isFrame(raw.f)) return false;
	const { t, m, b, g } = raw;
	if (m !== undefined)
		// The picture or chart is checked when it is read.
		return hasOnly(raw, { ...PLACE, m: isRecord, n: isLabel, s: isLabel, x: (v) => v === true });
	if (Array.isArray(g))
		return (
			hasOnly(raw, { ...PLACE, t: (v) => isTree(v, 'grpSp'), c: isFrame, g: () => true }) &&
			t !== undefined &&
			g.every((child) => isSharedNode(child, depth + 1))
		);
	const tag = Array.isArray(t) && t[0] === 'cxnSp' ? 'cxnSp' : 'sp';
	return (
		hasOnly(raw, { ...PLACE, t: (v) => isTree(v, tag), b: (v) => isTree(v, tag) }) &&
		t !== undefined &&
		(b === undefined || !!find(t as Tree, 'a14:m'))
	);
}

const hashIn = (tree: Tree): string | undefined => {
	const attrs = find(tree, 'blip')?.[1];
	return attrs ? attrs.h : undefined;
};

const flipsOf = (raw: Pick<SharedNode, 'r' | 'v'>) => ({
	...(raw.r && { rotation: raw.r }),
	...(raw.v?.includes('h') && { flipH: true }),
	...(raw.v?.includes('v') && { flipV: true }),
});

/** The transform that `placeOf` took apart. */
export const placeXml = (raw: Pick<SharedNode, 'f' | 'r' | 'v'>): string =>
	transform({ kind: 'shape', geometry: '', frame: toFrame(raw.f), ...flipsOf(raw) });

/** The shape of checked data; undefined when a picture or chart of it cannot be read. */
export function decodeNode(raw: SharedNode, codecs: ShapeCodecs): ShapeNode | undefined {
	const flips = flipsOf(raw);
	const frame = toFrame(raw.f);
	if (raw.m !== undefined) {
		const image = (raw.m as { kind?: unknown }).kind === 'image';
		const member = image ? codecs.image.decode(raw.m) : codecs.chart.decode(raw.m);
		if (!member) return undefined;
		return {
			kind: image ? 'picture' : 'graphicFrame',
			frame,
			geometry: 'rect',
			member,
			...flips,
			...(raw.n !== undefined && { name: raw.n }),
			...(raw.s !== undefined && { description: raw.s }),
			...(raw.x && { hidden: true }),
		};
	}
	const tree = raw.t!;
	const xfrm = transform({
		kind: 'shape',
		geometry: '',
		frame,
		...flips,
		...(raw.c && { childFrame: toFrame(raw.c) }),
	});
	const xml = raw.b ? equationXml(tree, raw.b, xfrm) : treeXml(tree, true, xfrm);
	const node = readShapeNode(parseXml(xml).documentElement);
	if (!node) return undefined;
	Object.assign(node, { frame, ...flips, sourceShapeXml: xml });
	const hash = hashIn(tree);
	if (hash !== undefined) {
		const part = codecs.partOfHash(hash);
		if (!part) return undefined;
		node.fillPicture = part;
	}
	if (!raw.g) return node;
	node.children = [];
	for (const child of raw.g) {
		const next = decodeNode(child, codecs);
		if (!next) return undefined;
		node.children.push(next);
	}
	return node;
}
