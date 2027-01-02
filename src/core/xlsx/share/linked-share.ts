// A picture at a web address as an entry of a shared workbook: the address, and the frame as checked
// data like that of a shape. Sharing requests nothing: each editor draws the picture under its own
// host's rule for linked pictures. The link of a click, the macro and the recolouring of the picture
// stay with the peer whose file has them.
import { parseTransform } from '../../drawingml/drawing-geometry';
import { pictureAddress } from '../../opc/picture-address';
import { NS, buildXml, first, parseXml, type XmlElement } from '../../xml/index';
import type { PartSpec } from '../collab/keyed';
import type {
	DrawingAnchor,
	DrawingPlacement,
	LinkedPicture,
	UnsupportedDrawingObject,
} from '../model';
import { drawingContent } from '../read/drawing';
import { nonVisual } from '../read/drawing-frames';
import { linkedPictureAt } from '../read/linked-picture';
import { boolAttr } from '../read/xml-util';
import { anchorXml } from '../write/drawing-anchor';
import { isPlacedAnchor } from './asset-share';
import { hasOnly, isRecord, sameJson } from './checks';
import { graft } from './shape-graft';
import { PLACE, placeOf, placeXml, type SharedNode } from './shape-node';
import { isPlacement, own, placementOf } from './shape-share';
import { isTree, type Tree, treeOf, treeXml } from './shape-tree';

type LinkedDrawing = UnsupportedDrawingObject & { linkedPicture: LinkedPicture };

interface SharedLinked extends Partial<Pick<SharedNode, 'f' | 'r' | 'v'>> {
	kind: 'linked';
	url: string;
	/** `cNvPr`, `spPr`, `style`, `srcRect`, and how the picture fills the frame. */
	id: Tree;
	look: Tree;
	style?: Tree;
	crop?: Tree;
	fill?: Tree;
	p?: DrawingPlacement;
	anchor: DrawingAnchor;
}
type Content = Omit<SharedLinked, 'anchor'>;

const MAX_SIZE = 262_144;
/** More linked pictures than this on one sheet are not read from a room. */
const MAX_PICTURES = 1_000;

/** What the markup of each picture was last read as; an edit replaces the markup. */
const encodings = new WeakMap<LinkedDrawing, { xml: string | undefined; content: unknown }>();

/** The name in the `cNvPr` of an entry. */
export const treeName = (raw: unknown): string | undefined => {
	const attributes = (raw as { id?: unknown[] } | null)?.id?.[1] as { name?: unknown } | null;
	const name = attributes?.name;
	return typeof name === 'string' ? name : undefined;
};

const isFill = (v: unknown): v is Tree => isTree(v, 'stretch') || isTree(v, 'tile');
const FIELDS = {
	...PLACE,
	kind: (v: unknown) => v === 'linked',
	url: (v: unknown) => typeof v === 'string' && pictureAddress(v) === v,
	id: (v: unknown) => isTree(v, 'cNvPr'),
	look: (v: unknown) => isTree(v, 'spPr'),
	style: (v: unknown) => isTree(v, 'style'),
	crop: (v: unknown) => isTree(v, 'srcRect'),
	fill: isFill,
	p: isPlacement,
	anchor: isPlacedAnchor,
};

const isShared = (raw: unknown): raw is SharedLinked =>
	isRecord(raw) &&
	['kind', 'url', 'id', 'look', 'anchor'].every((key) => Object.hasOwn(raw, key)) &&
	hasOnly(raw, FIELDS) &&
	(raw.f !== undefined || (raw.r === undefined && raw.v === undefined)) &&
	JSON.stringify(raw).length <= MAX_SIZE;

const tree = (element: XmlElement | undefined): Tree | undefined =>
	element && treeOf(element, element.localName);

function contentOf({ sourceXml, linkedPicture }: LinkedDrawing): Content | undefined {
	const root = sourceXml ? parseXml(sourceXml).documentElement : undefined;
	const picture = root && drawingContent(root);
	const identity = picture && nonVisual(picture);
	const look = first(picture, 'spPr', NS.xdr);
	if (!root || !identity || !look) return undefined;
	const source = first(picture, 'blipFill', NS.xdr);
	const placed = parseTransform(first(look, 'xfrm', NS.a));
	const placement = placementOf(root, false);
	const style = tree(first(picture, 'style', NS.xdr));
	const crop = tree(first(source, 'srcRect', NS.a));
	const fill = tree(first(source, 'stretch', NS.a) ?? first(source, 'tile', NS.a));
	return {
		kind: 'linked',
		url: linkedPicture.url,
		id: treeOf(identity, 'cNvPr'),
		look: treeOf(look, 'spPr'),
		...(style && { style }),
		...(crop && { crop }),
		...(fill && { fill }),
		...(placed &&
			placeOf({
				frame: placed.frame,
				...(placed.rotation && { rotation: placed.rotation }),
				...(placed.flipHorizontal && { flipH: true }),
				...(placed.flipVertical && { flipV: true }),
			})),
		...(placement && { p: placement }),
	};
}

function encode(drawing: LinkedDrawing): Content | undefined {
	const known = encodings.get(drawing);
	if (known && known.xml === drawing.sourceXml) return known.content as Content | undefined;
	const content = contentOf(drawing);
	const anchor = { from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 }, ext: { cx: 1, cy: 1 } };
	const shared = content && isShared({ ...content, anchor }) ? content : undefined;
	encodings.set(drawing, { xml: drawing.sourceXml, content: shared });
	return shared;
}

const shownBy = (url: string, sourceXml: string, anchor: DrawingAnchor): LinkedDrawing => {
	const picture = drawingContent(parseXml(sourceXml).documentElement)!;
	const identity = nonVisual(picture);
	return {
		kind: 'unsupported',
		description: 'linked picture',
		anchor,
		sourceXml,
		...(boolAttr(identity, 'hidden') && { hidden: true }),
		linkedPicture: linkedPictureAt(url, picture, identity),
	};
};

/** Markup of this editor's own, without the link: what a save adds that to is `linkPicture`. */
function markupOf({ id, look, style, crop, fill, p, f, r, v, anchor }: SharedLinked): string {
	const xfrm = f ? placeXml({ f, ...(r !== undefined && { r }), ...(v && { v }) }) : '';
	const picture =
		`<xdr:pic><xdr:nvPicPr>${treeXml(id)}<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
		`<xdr:blipFill><a:blip/>${crop ? treeXml(crop) : ''}${fill ? treeXml(fill) : '<a:stretch/>'}</xdr:blipFill>` +
		`${treeXml(look, false, xfrm)}${style ? treeXml(style) : ''}</xdr:pic>`;
	return own(anchorXml(anchor, picture, p?.editAs ?? 'oneCell', p));
}

export const linkedSpec = (): PartSpec<LinkedDrawing> => {
	let left = MAX_PICTURES;
	return {
		encode: (drawing) => {
			const content = encode(drawing);
			return content && { ...content, anchor: structuredClone(drawing.anchor) };
		},
		decode: (raw) => {
			if (left <= 0 || !isShared(raw)) return undefined;
			left--;
			const { anchor, ...content } = structuredClone(raw);
			const drawing = shownBy(raw.url, markupOf(raw), anchor);
			encodings.set(drawing, { xml: drawing.sourceXml, content });
			return drawing;
		},
		natural: treeName,
		adopt: (decoded, local) => {
			if (!local?.sourceXml) return;
			const before = encode(local);
			const now = encode(decoded);
			if (!before || !now) return;
			if (!sameJson({ ...before, id: 0 }, { ...now, id: 0 })) return;
			// The frame is the same, so the rest of this peer's markup stays with it.
			const root = parseXml(local.sourceXml).documentElement;
			const picture = drawingContent(root);
			const identity = picture && nonVisual(picture);
			if (!identity || !graft(identity, 'cNvPr', now.id)) return;
			const xml = sameJson(before.id, now.id) ? local.sourceXml : buildXml(root);
			const { hidden: _hidden, ...next } = shownBy(now.url, xml, decoded.anchor);
			Object.assign(decoded, next);
			encodings.set(decoded, { xml, content: now });
		},
		recall: true,
	};
};
