// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Reads a WordprocessingML group shape (`wpg:wgp`) into a composite `ShapeSpec` so the editor,
// Print Layout and PDF export render grouped drawings as vector graphics instead of placeholders.
import { CHART_GRAPHIC_URI, CHARTEX_GRAPHIC_URI, parseChartGraphic } from './chart-model';
import type { Relationship } from './package-parts';
import type { TextBoxContent } from './inline-model';
import type { GroupPicture, GroupShapeChild, ShapeSpec } from './shape-model';
import { parseDrawingFill, parseDrawingLine } from '../drawingml/drawing-fill';
import { A_NS, parseShapeElement, WPS_NS } from './shape-parse';
import { EMU_PER_PIXEL } from './units';
import { first, getW, isElement, WORD_NS, type XmlElement } from './xml';
import { parseHalfPoints } from './simple-types';
import { drawingBounds, type DrawingBox } from './drawing-arrange';
import { rotateDelta } from '../geometry/element-transform';

export const WPG_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
export const WPC_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
export const LOCKED_CANVAS_NS = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';

function childNS(
	parent: XmlElement | undefined,
	ns: string,
	local: string,
): XmlElement | undefined {
	if (!parent) return undefined;
	for (const node of Array.from(parent.childNodes))
		if (isElement(node) && node.namespaceURI === ns && node.localName === local) return node;
	return undefined;
}

const emuPx = (value: string | null) => {
	const parsed = value ? Number(value) : NaN;
	return Number.isFinite(parsed) ? parsed / EMU_PER_PIXEL : 0;
};

function childBox(xfrm: XmlElement | undefined): {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
} {
	const off = childNS(xfrm, A_NS, 'off');
	const ext = childNS(xfrm, A_NS, 'ext');
	return {
		xPx: emuPx(off?.getAttribute('x') ?? null),
		yPx: emuPx(off?.getAttribute('y') ?? null),
		widthPx: Math.max(0, emuPx(ext?.getAttribute('cx') ?? null)),
		heightPx: Math.max(0, emuPx(ext?.getAttribute('cy') ?? null)),
	};
}

export type ParseGroupChildTextBox = (
	wsp: XmlElement,
	childId: string,
) => TextBoxContent | undefined;

/** Reads a grouped `pic:pic` whose picture part resolves. */
export type ParseGroupPicture = (pic: XmlElement) => GroupPicture | undefined;

/** What a group's parser reads its children with. */
interface GroupReaders {
	rels: ReadonlyMap<string, Relationship>;
	parseTextBox?: ParseGroupChildTextBox | undefined;
	parsePicture?: ParseGroupPicture | undefined;
}

/** Content bounds in the parent's coordinates, even when a nested group has an oversized frame. */
function groupChildBounds({ xPx, yPx, widthPx, heightPx, shape }: GroupShapeChild): DrawingBox {
	const extent = shape?.groupExtent;
	const content = shape?.groupChildren && drawingBounds(shape.groupChildren.map(groupChildBounds));
	const sx = extent ? widthPx / extent.widthPx : 1;
	const sy = extent ? heightPx / extent.heightPx : 1;
	const left = content && extent ? (content.x - extent.xPx) * sx : 0;
	const top = content && extent ? (content.y - extent.yPx) * sy : 0;
	const right = content && extent ? left + content.width * sx : widthPx;
	const bottom = content && extent ? top + content.height * sy : heightPx;
	const cx = widthPx / 2;
	const cy = heightPx / 2;
	const corners = [
		[left, top],
		[right, top],
		[right, bottom],
		[left, bottom],
	] as const;
	const points = corners.map(([x, y]) => {
		const rotated = rotateDelta(
			(x - cx) * (shape?.flipH ? -1 : 1),
			(y - cy) * (shape?.flipV ? -1 : 1),
			-(shape?.rotation ?? 0),
		);
		return { x: xPx + cx + rotated.x, y: yPx + cy + rotated.y, width: 0, height: 0 };
	});
	return drawingBounds(points)!;
}

function parseGroupNode(
	wgp: XmlElement,
	readers: GroupReaders,
	depth = 0,
	idPrefix = '',
	canvasExtent?: { widthPx: number; heightPx: number },
): ShapeSpec | undefined {
	if (depth >= 32) return undefined;
	const { rels, parseTextBox, parsePicture } = readers;
	const lockedCanvas = wgp.namespaceURI === LOCKED_CANVAS_NS;
	const canvas = wgp.namespaceURI === WPC_NS;
	const groupNs = lockedCanvas || wgp.namespaceURI === A_NS ? A_NS : WPG_NS;
	const grpSpPr = childNS(wgp, groupNs, 'grpSpPr');
	const xfrm = childNS(grpSpPr, A_NS, 'xfrm');
	const chOff = childNS(xfrm, A_NS, 'chOff');
	const chExt = childNS(xfrm, A_NS, 'chExt');
	const off = childNS(xfrm, A_NS, 'off');
	const ext = childNS(xfrm, A_NS, 'ext');
	const groupChildren: GroupShapeChild[] = canvas ? canvasFrame(wgp, canvasExtent) : [];
	let groupCanUngroup = groupNs === WPG_NS && !canvas;
	// Fills and effects of the group itself, and members that are not read, are only in its XML.
	let sourceOnly = Boolean(
		grpSpPr && Array.from(grpSpPr.childNodes).some((node) => isElement(node) && node !== xfrm),
	);
	let sourceIndex = -1;
	for (const node of Array.from(wgp.childNodes)) {
		if (!isElement(node)) continue;
		sourceIndex++;
		// Each child added below records the element it came from.
		const before = groupChildren.length;
		const tag = () => {
			if (groupChildren.length > before)
				groupChildren[groupChildren.length - 1]!.sourceIndex = sourceIndex;
			else if (
				node.namespaceURI !== WPG_NS ||
				!['cNvPr', 'cNvGrpSpPr', 'grpSpPr'].includes(node.localName)
			)
				sourceOnly = true;
		};
		try {
			readGroupChild(node);
		} finally {
			tag();
		}
	}
	function readGroupChild(node: XmlElement): void {
		if (node.namespaceURI === PIC_NS && node.localName === 'pic') {
			groupCanUngroup = false;
			const picture = parsePicture?.(node);
			if (picture)
				groupChildren.push({
					...childBox(childNS(childNS(node, PIC_NS, 'spPr'), A_NS, 'xfrm')),
					picture,
				});
			return;
		}
		if (canvas && node.namespaceURI === WPC_NS && ['bg', 'whole'].includes(node.localName)) return;
		const wordShape = node.namespaceURI === WPS_NS && node.localName === 'wsp';
		const drawingShape =
			groupNs === A_NS && node.namespaceURI === A_NS && ['sp', 'cxnSp'].includes(node.localName);
		if (wordShape || drawingShape) {
			const parsed = parseShapeElement(node, false);
			if (!parsed) {
				groupCanUngroup = false;
				return;
			}
			const metadata = childNS(node, WPS_NS, 'cNvPr');
			const id = metadata?.getAttribute('id');
			const name = metadata?.getAttribute('name');
			const identity = id && name ? { id, name } : undefined;
			const richText = wordShape
				? parseTextBox?.(node, `${idPrefix}${groupChildren.length}`)
				: undefined;
			groupCanUngroup &&= Boolean(parsed.editable && !parsed.text?.some(Boolean) && !richText);
			const runs = parsed.text?.some(Boolean)
				? Array.from(node.getElementsByTagNameNS(WORD_NS, 'r'))
				: [];
			const sizes = new Set(
				runs.map((run) => parseHalfPoints(getW(first(first(run, 'rPr'), 'sz'), 'val'))),
			);
			const [size] = sizes;
			const shape = sizes.size === 1 && size ? { ...parsed, groupTextSizePt: size / 2 } : parsed;
			const box = childBox(childNS(childNS(node, wordShape ? WPS_NS : A_NS, 'spPr'), A_NS, 'xfrm'));
			groupChildren.push({
				...box,
				shape,
				...(identity ? { identity } : {}),
				...(richText ? { textBoxContent: richText } : {}),
			});
		} else if (node.namespaceURI === WPG_NS && node.localName === 'graphicFrame') {
			groupCanUngroup = false;
			const graphic = childNS(childNS(node, A_NS, 'graphic'), A_NS, 'graphicData');
			const uri = graphic?.getAttribute('uri');
			if (!graphic || (uri !== CHART_GRAPHIC_URI && uri !== CHARTEX_GRAPHIC_URI)) return;
			const properties = childNS(node, WPG_NS, 'cNvPr');
			const altText = properties?.getAttribute('descr');
			groupChildren.push({
				...childBox(childNS(node, WPG_NS, 'xfrm')),
				chart: parseChartGraphic(graphic, properties, rels, false),
				graphicUri: uri,
				...(altText ? { altText } : {}),
			});
		} else if (
			node.namespaceURI === groupNs &&
			(node.localName === 'grpSp' || node.localName === 'wgp')
		) {
			groupCanUngroup = false;
			const nested = parseGroupNode(
				node,
				readers,
				depth + 1,
				`${idPrefix}${groupChildren.length}-`,
			);
			if (!nested) return;
			const box = childBox(childNS(childNS(node, groupNs, 'grpSpPr'), A_NS, 'xfrm'));
			groupChildren.push({ ...box, shape: nested });
		} else if (
			node.namespaceURI !== WPG_NS ||
			!['cNvGrpSpPr', 'grpSpPr'].includes(node.localName)
		) {
			groupCanUngroup = false;
		}
	}
	if (!groupChildren.length) return undefined;
	if (canvas && canvasExtent)
		return {
			preset: 'rect',
			fill: { kind: 'none' },
			line: { fill: { kind: 'none' } },
			groupChildren,
			groupExtent: { xPx: 0, yPx: 0, ...canvasExtent },
			editable: false,
			textEditable: false,
		};
	const chW = emuPx(chExt?.getAttribute('cx') ?? null) || emuPx(ext?.getAttribute('cx') ?? null);
	const chH = emuPx(chExt?.getAttribute('cy') ?? null) || emuPx(ext?.getAttribute('cy') ?? null);
	// A locked canvas with no explicit child extent is sized by the drawing it holds.
	const bounds =
		lockedCanvas && (!chW || !chH) ? drawingBounds(groupChildren.map(groupChildBounds)) : undefined;
	const chX =
		!chW && bounds ? bounds.x : emuPx(chOff?.getAttribute('x') ?? off?.getAttribute('x') ?? null);
	const chY =
		!chH && bounds ? bounds.y : emuPx(chOff?.getAttribute('y') ?? off?.getAttribute('y') ?? null);
	const maxX = groupChildren.reduce((max, item) => Math.max(max, item.xPx + item.widthPx), chX);
	const maxY = groupChildren.reduce((max, item) => Math.max(max, item.yPx + item.heightPx), chY);
	const rot = Number(xfrm?.getAttribute('rot'));
	return {
		preset: 'rect',
		fill: { kind: 'none' },
		line: { fill: { kind: 'none' } },
		...(lockedCanvas ? { lockedCanvas: true } : {}),
		groupChildren,
		...(groupCanUngroup ? { groupCanUngroup: true } : {}),
		...(sourceOnly ? { sourceOnly: true } : {}),
		groupExtent: {
			xPx: chX,
			yPx: chY,
			widthPx: Math.max(1 / EMU_PER_PIXEL, chW || bounds?.width || maxX - chX),
			heightPx: Math.max(1 / EMU_PER_PIXEL, chH || bounds?.height || maxY - chY),
		},
		...(Number.isFinite(rot) && rot !== 0
			? { rotation: Math.round((rot / 60000) * 100) / 100 }
			: {}),
		...(xfrm?.getAttribute('flipH') === '1' ? { flipH: true } : {}),
		...(xfrm?.getAttribute('flipV') === '1' ? { flipV: true } : {}),
		editable: false,
		textEditable: false,
	};
}

/**
 * A drawing canvas's background (`wpc:bg`) and outline (`wpc:whole`) as a rectangle behind its
 * drawings, which sit in the canvas's own extent from its top left corner.
 */
function canvasFrame(
	wpc: XmlElement,
	extent: { widthPx: number; heightPx: number } | undefined,
): GroupShapeChild[] {
	const fill = parseDrawingFill(childNS(wpc, WPC_NS, 'bg'));
	const line = parseDrawingLine(childNS(childNS(wpc, WPC_NS, 'whole'), A_NS, 'ln'));
	const visibleFill = fill && fill.kind !== 'none' && fill.kind !== 'unsupported';
	if (!extent || (!visibleFill && !line?.fill)) return [];
	return [
		{
			xPx: 0,
			yPx: 0,
			...extent,
			shape: {
				preset: 'rect',
				fill: visibleFill ? fill : { kind: 'none' },
				line: line?.fill ? line : { fill: { kind: 'none' } },
			},
		},
	];
}

/**
 * Parses a `wpg:wgp` group, a locked canvas or a `wpc:wpc` drawing canvas (whose drawings sit in
 * `canvasExtent`, the drawing's own size) inside `a:graphicData`, or undefined when it holds no
 * drawable shapes.
 */
export function parseGroupShape(
	graphicData: XmlElement | undefined,
	rels: ReadonlyMap<string, Relationship>,
	parseTextBox?: ParseGroupChildTextBox,
	parsePicture?: ParseGroupPicture,
	canvasExtent?: { widthPx: number; heightPx: number },
): ShapeSpec | undefined {
	const readers = { rels, parseTextBox, parsePicture };
	const canvas = childNS(graphicData, WPC_NS, 'wpc');
	if (canvas) return parseGroupNode(canvas, readers, 0, '', canvasExtent);
	const wgp =
		childNS(graphicData, LOCKED_CANVAS_NS, 'lockedCanvas') ??
		(graphicData?.getElementsByTagNameNS(WPG_NS, 'wgp')[0] as XmlElement | undefined);
	return wgp ? parseGroupNode(wgp, readers) : undefined;
}
