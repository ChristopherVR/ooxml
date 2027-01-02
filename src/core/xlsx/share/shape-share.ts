// Shapes, text boxes, WordArt, connectors and groups as entries of a shared workbook. An entry is
// what a save would write of the shape, as checked data (`shape-node.ts`), so WordArt and shape
// formats travel whole; macros, links, connection ids and extensions stay with the peer whose file
// has them, also when someone else changes the shape (`shape-graft.ts`).
import { NS, buildXml, parseXml, type XmlElement } from '../../xml/index';
import type {
	DrawingAnchor,
	DrawingObject,
	DrawingPlacement,
	UnsupportedDrawingObject,
	Worksheet,
} from '../model';
import type { ShapeNode } from '../model-shapes';
import { reanchorTurned, repairTurnedAnchors, swapsAnchorSides } from '../layout/turned-box';
import { drawingContent } from '../read/drawing';
import { readShapeNode } from '../read/shape';
import { att, boolAttr } from '../read/xml-util';
import { patchWordArtShape } from '../word-art';
import { nativeShapeXml, patchNativeShape, patchTransform } from '../write/native-shape';
import type { PartSpec } from '../collab/keyed';
import { hasOnly, isAnchor, isRecord, sameJson } from './checks';
import {
	decodeNode,
	encodeNode,
	isSharedNode,
	type ShapeCodecs,
	type SharedNode,
} from './shape-node';
import { graft } from './shape-graft';
import { withLinks } from './shape-links';
import { find, type Tree } from './shape-tree';

export type ShapeDrawing = UnsupportedDrawingObject & { shape: ShapeNode };

export const isShapeDrawing = (drawing: DrawingObject): drawing is ShapeDrawing =>
	drawing.kind === 'unsupported' && drawing.shape !== undefined;

/** A place, which says by itself that it is that of a shape turned onto its side. */
type SharedAnchor = DrawingAnchor & { turned?: true };

/** Where a shape is, and what it is: two people can change one each. */
interface SharedShape {
	kind: 'shape';
	anchor: SharedAnchor;
	node: SharedNode;
	p?: DrawingPlacement;
}
type Content = Omit<SharedShape, 'anchor'>;

/** A shape whose entry would be larger stays with its peer. */
const MAX_SIZE = 1_048_576;
/** More shapes than this on one sheet are not read from a room. */
const MAX_SHAPES = 10_000;

interface Encoded {
	xml: string | undefined;
	state: string;
	content: Content | undefined;
	/** The pictures it shows, whose bytes a writer publishes. */
	parts: readonly (readonly [string, string])[];
}

/** What each shape was last sent or read as: an edit elsewhere must not serialize a shape again. */
const encodings = new WeakMap<object, Encoded>();

const stateOf = ({ shape, shapeEdit, wordArtEdited, placement }: ShapeDrawing): string =>
	JSON.stringify([shape, shapeEdit, wordArtEdited, placement]);

export const isPlacement = (raw: unknown): raw is DrawingPlacement =>
	isRecord(raw) &&
	hasOnly(raw, {
		editAs: (v) => v === 'twoCell' || v === 'oneCell' || v === 'absolute',
		locked: (v) => v === false,
		printed: (v) => v === false,
	});

/** The placement in the anchor's markup; none where it is as this editor writes one by itself. */
export function placementOf(root: XmlElement, group: boolean): DrawingPlacement | undefined {
	const client = root.getElementsByTagNameNS(NS.xdr, 'clientData')[0];
	const editAs =
		root.localName === 'twoCellAnchor' ? (att(root, 'editAs') ?? 'twoCell') : 'oneCell';
	const out: DrawingPlacement = {};
	if (editAs !== (group ? 'twoCell' : 'oneCell') && root.localName === 'twoCellAnchor')
		out.editAs = editAs as NonNullable<DrawingPlacement['editAs']>;
	if (boolAttr(client, 'fLocksWithSheet') === false) out.locked = false;
	if (boolAttr(client, 'fPrintsWithSheet') === false) out.printed = false;
	return isPlacement(out) && Object.keys(out).length ? out : undefined;
}

/** The anchor's markup with the edits that a save would still have to make in it. */
function anchorRoot(drawing: ShapeDrawing): XmlElement | undefined {
	if (!drawing.sourceXml) return undefined;
	const xml = drawing.wordArtEdited
		? patchWordArtShape(drawing.sourceXml, drawing.shape)
		: drawing.sourceXml;
	return parseXml(drawing.shapeEdit ? patchNativeShape(xml, drawing.shape, drawing.shapeEdit) : xml)
		.documentElement;
}

function contentOf(drawing: ShapeDrawing, codecs: ShapeCodecs): Content | undefined {
	const root = anchorRoot(drawing);
	const element = root && drawingContent(root);
	if (root && !element) return undefined;
	const node = encodeNode(drawing.shape, codecs, element);
	const placement = root
		? placementOf(root, drawing.shape.kind === 'group')
		: drawing.placement && Object.keys(drawing.placement).length
			? drawing.placement
			: undefined;
	const content: Content | undefined = node && {
		kind: 'shape',
		node: JSON.parse(JSON.stringify(node)) as SharedNode,
		...(placement && { p: { ...placement } }),
	};
	return content && JSON.stringify(content).length <= MAX_SIZE ? content : undefined;
}

/** The room's part of a drawing, from the last time if it is as it was. */
function encodeShape(drawing: ShapeDrawing, codecs: ShapeCodecs): Content | undefined {
	const state = stateOf(drawing);
	const known = encodings.get(drawing);
	if (
		known?.state === state &&
		known.xml === drawing.sourceXml &&
		known.parts.every(([part, type]) => codecs.hashOfPart(part, type) !== undefined)
	)
		return known.content;
	const parts = new Map<string, string>();
	const content = contentOf(drawing, {
		...codecs,
		hashOfPart: (part, type) => {
			parts.set(part, type);
			return codecs.hashOfPart(part, type);
		},
		image: {
			...codecs.image,
			encode: (image) => {
				parts.set(image.partName, image.contentType);
				return codecs.image.encode(image);
			},
		},
	});
	encodings.set(drawing, {
		xml: drawing.sourceXml,
		state,
		content,
		parts: content ? [...parts] : [],
	});
	return content;
}

/** The angle that the place of a received shape is for, where its sides are or should be swapped. */
const turns = new WeakMap<DrawingObject, number>();

/**
 * Turns the places on `sheet` that a move and a turn at the same moment left behind. The size in
 * the markup of a turned shape has to fit its place, or a reader takes the place for one that is
 * not swapped yet.
 */
export function settleTurns(sheet: Worksheet): boolean {
	let changed = false;
	for (const drawing of sheet.drawings) {
		const from = turns.get(drawing);
		if (from === undefined || !isShapeDrawing(drawing)) continue;
		turns.delete(drawing);
		const { anchor, shape } = drawing;
		drawing.anchor = reanchorTurned(sheet, anchor, from, shape.rotation);
		changed ||= drawing.anchor !== anchor;
		const asRead = { ...drawing };
		repairTurnedAnchors(sheet, [asRead]);
		if (asRead.anchor === drawing.anchor) continue;
		const { width, height } = shape.frame;
		shape.frame = { ...shape.frame, width: height, height: width };
		if (drawing.sourceXml) drawing.shapeEdit = { ...drawing.shapeEdit, extent: true };
	}
	return changed;
}

const describe = ({ kind, textBox }: ShapeNode): string =>
	kind === 'shape' && textBox ? 'text box' : kind;

const isSharedShape = (raw: unknown): raw is SharedShape =>
	isRecord(raw) &&
	hasOnly(raw, {
		kind: (v) => v === 'shape',
		anchor: (v) => {
			if (!isRecord(v)) return false;
			const { turned, ...anchor } = v;
			return isAnchor(anchor) && (turned === undefined || turned === true);
		},
		node: isSharedNode,
		p: isPlacement,
	}) &&
	raw.kind === 'shape' &&
	raw.anchor !== undefined &&
	raw.node !== undefined &&
	JSON.stringify(raw).length <= MAX_SIZE;

/** Makes `target` the drawing `next`: the object a list was given stays the one it holds. */
function become(target: ShapeDrawing, next: ShapeDrawing, content: Content): void {
	for (const key of Object.keys(target)) delete (target as unknown as Record<string, unknown>)[key];
	// Edits change a shape in place, and another drawing may have been made from the same one.
	Object.assign(target, next, { shape: structuredClone(next.shape) });
	noteContent(target, content);
}

const partsOf = (node: ShapeNode): (readonly [string, string])[] => {
	const own = node.fillPicture ?? (node.member?.kind === 'image' ? node.member : undefined);
	return [
		...(own ? [[own.partName, own.contentType] as const] : []),
		...(node.children ?? []).flatMap(partsOf),
	];
};

const noteContent = (drawing: ShapeDrawing, content: Content): void =>
	void encodings.set(drawing, {
		xml: drawing.sourceXml,
		state: stateOf(drawing),
		content,
		parts: partsOf(drawing.shape),
	});

/** The shape of this peer changed to what the room has, with what the room does not carry. */
function keepMarkup(
	decoded: ShapeDrawing,
	local: ShapeDrawing,
	{ node }: Content,
	before: SharedNode | undefined,
): ShapeDrawing | undefined {
	const tree = node.t;
	if (!before?.t || !tree || tree[0] !== before.t[0] || node.b || before.b) return undefined;
	if (!sameJson(find(before.t, 'blip')?.[1], find(tree, 'blip')?.[1])) return undefined;
	const { anchor } = decoded;
	const root = anchorRoot(local);
	const { shape } = decoded;
	if (shape.kind === 'group') {
		// The markup of the children can only stay where they are the same.
		if (!sameJson(node.g, before.g)) return undefined;
		const children = local.shape.children ?? [];
		if (!root) return { ...decoded, shape: { ...shape, children } };
		const element = drawingContent(root);
		if (!element || !graft(element, 'grpSp', tree)) return undefined;
		patchTransform(element, shape, true);
		const { sourceShapeXml: _shell, ...rest } = shape;
		return { ...plain(local, anchor), shape: { ...rest, children }, sourceXml: buildXml(root) };
	}
	const element = root
		? drawingContent(root)
		: local.shape.sourceShapeXml || local.shape.localMacro
			? parseXml(own(nativeShapeXml(local.shape, () => 1))).documentElement
			: undefined;
	if (!element || !graft(element, tree[0], tree)) return undefined;
	patchTransform(element, shape, true);
	const read = readShapeNode(element);
	if (!read) return undefined;
	if (shape.fillPicture) read.fillPicture = shape.fillPicture;
	if (root) return { ...plain(local, anchor), shape: read, sourceXml: buildXml(root) };
	return { ...decoded, shape: { ...read, sourceShapeXml: buildXml(element) } };
}

/** The declaration in the first tag only: a name or an alternative text can look like one. */
const DECLARED = /^<[^\s/>]+(?:\s+(?!xmlns:xdr=)[^\s=/>]+="[^"]*")*\s+xmlns:xdr=/;

/** Markup of a new shape uses the prefixes of the drawing it goes into. */
export const own = (xml: string): string =>
	DECLARED.test(xml)
		? xml
		: xml.replace(/^<([\w:]+)/, `<$1 xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}"`);

const plain = (local: ShapeDrawing, anchor: DrawingAnchor): UnsupportedDrawingObject => ({
	kind: 'unsupported',
	description: local.description,
	anchor,
});

export function shapeSpec(codecs: ShapeCodecs): PartSpec<ShapeDrawing> {
	let left = MAX_SHAPES;
	return {
		encode: (drawing) => {
			const content = encodeShape(drawing, codecs);
			return (
				content && {
					...content,
					anchor: {
						...JSON.parse(JSON.stringify(drawing.anchor)),
						...(swapsAnchorSides(drawing.shape.rotation) && { turned: true }),
					},
				}
			);
		},
		decode: (raw) => {
			if (left <= 0 || !isSharedShape(raw)) return undefined;
			const shape = decodeNode(raw.node, codecs);
			if (!shape) return undefined;
			left--;
			const {
				anchor: { turned, ...anchor },
				...content
			} = raw;
			const drawing: ShapeDrawing = {
				kind: 'unsupported',
				description: describe(shape),
				anchor: structuredClone(anchor),
				...(raw.p && { placement: { ...raw.p } }),
				shape,
			};
			noteContent(drawing, content);
			if (turned || swapsAnchorSides(shape.rotation)) turns.set(drawing, turned ? 90 : 0);
			return drawing;
		},
		natural: (raw) => {
			const tree = isRecord(raw) && isRecord(raw.node) ? raw.node.t : undefined;
			const attrs = Array.isArray(tree) && find(tree as Tree, 'cNvPr')?.[1];
			return attrs ? attrs.name : undefined;
		},
		adopt: (decoded, local) => {
			const content = encodings.get(decoded)?.content;
			if (!local || !content) return;
			const before = encodeShape(local, codecs);
			if (before && sameJson(before.node, content.node) && sameJson(before.p, content.p)) {
				become(decoded, { ...local, anchor: decoded.anchor }, content);
				return;
			}
			if (!sameJson(before?.p, content.p)) return;
			const linked = before && withLinks(local, before.node, content.node);
			const next = linked
				? { ...linked, anchor: decoded.anchor }
				: keepMarkup(decoded, local, content, before?.node);
			if (next && sameJson(encodeShape(next, codecs), content)) become(decoded, next, content);
		},
		recall: true,
	};
}
