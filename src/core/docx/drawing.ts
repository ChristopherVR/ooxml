import { svgPictureRelationship } from '../drawingml/svg-picture';
import { parseDrawingEffects } from '../drawingml/drawing-effects';
import { parseDrawingPictureFill } from '../drawingml/picture-fill';
import { readPictureLayer, type DrawingPictureLayer } from '../drawingml/picture-layer';
import { imageContentType as guessContentType } from '../drawingml/image-content-type';
import { parseCssDeclarations } from '../text/css-values';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Parses w:drawing (wp:inline / wp:anchor pictures) and legacy w:pict (VML) into InlineImage.
// Adapted layout/EMU-conversion approach from pptx-viewer-new packages/core/src/core (DrawingML
// picture parsing); reimplemented here against @xmldom/xmldom instead of that package's DOM layer.
import { readDrawingTransform } from './drawing-transform';
import { readPictureLook } from './picture-look';
import type { Block, InlineImage, PicturePlacement, TextBoxContent } from './model';
import type { HorizontalRule } from './inline-model';
import { parseDrawingBodyProperties } from '../drawingml/read-text-body';
import {
	contentTypeForPart,
	resolveInternalTarget,
	type ContentTypes,
	type Relationship,
} from './package-parts';
import { definedProps } from './defined-props';
import { isDecorative } from './drawing-decorative';
import { readLinkedPicture } from './linked-picture';
import { parseWatermarkShape } from './watermark';
import { parsePictureWatermarkShape } from './picture-watermark';
import { parseVmlInk } from './vml-ink';
import { parseVmlLine } from './vml-line';
import {
	vmlFloat,
	vmlImageData,
	vmlImageId,
	vmlLengthPx,
	vmlPictureFill,
	vmlPictureShape,
	VML_NS,
} from './vml-placement';
import { parseVmlTextBox } from './vml-text-box';
import { isVmlHidden, parseVmlAbsoluteShape, vmlTransform } from './vml-shape';
import { parseSignatureLineShape } from './signature-line';
import { parseWebVideo } from './web-video';
import { isSimpleTextBox, textBoxHasBorder } from './text-box-source';
import { readWordArtStyle } from './word-art';
import { isTextBoxShape, parseShape, shapeElement } from './shape-parse';
import { LOCKED_CANVAS_NS, parseGroupShape, WPC_NS } from './group-shape';
import type { GroupPicture } from './shape-model';
import { getR, isElement, type XmlElement } from './xml';
import { isStRelFromH, isStRelFromV } from './generated/wml-simple-types';
import { parseOoxmlPercent } from '../color/color-primitives';
import type { DrawingRelativeSize } from './inline-model';
import { enumValue } from './parse-diagnostics';
import { DIAGRAM_GRAPHIC_URI, parseDiagramGraphic } from './diagram';
import { CHART_GRAPHIC_URI, CHARTEX_GRAPHIC_URI, parseChartGraphic } from './chart-model';
import { MODEL3D_URI } from '../drawingml/model3d';
import { isOleDrawing, model3dDrawing, parseOleDrawing } from './drawing-payload';
import { parseInkGraphic, WORD_INK_GRAPHIC_URI } from './ink';

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const WP14_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PICTURE_GRAPHIC_URI = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
/** Word's default `distL`/`distR`, 1/8 in. */
const DEFAULT_WRAP_DISTANCE_PX = 12;
/** 914400 EMU per inch, 96 CSS px per inch. */
export { EMU_PER_PIXEL } from './units';
import { EMU_PER_PIXEL } from './units';

export interface DrawingContext {
	rels: ReadonlyMap<string, Relationship>;
	contentTypes: ContentTypes;
	mediaParts: ReadonlySet<string>;
	/** The pixel sizes read for pictures that tile a VML shape, by part (`readTiledPictureSizes`). */
	pictureSizes?: Map<string, { width: number; height: number } | undefined>;
	/** Parses a story container (a text box's `w:txbxContent`) with the body's block parser. */
	parseBlocks?: (container: XmlElement, idPrefix: string) => Block[];
}

function firstNS(
	parent: XmlElement | undefined,
	ns: string,
	local: string,
): XmlElement | undefined {
	if (!parent) return undefined;
	for (const child of Array.from(parent.childNodes))
		if (isElement(child) && child.namespaceURI === ns && child.localName === local) return child;
	return undefined;
}
/**
 * A child of `wp:anchor` by name, looking inside `mc:AlternateContent` when it is not a direct
 * child: the `wp14` choice Word 2010+ reads first, then the fallback.
 */
function anchorChild(anchor: XmlElement, local: string, ns = WP_NS): XmlElement | undefined {
	const direct = firstNS(anchor, ns, local);
	if (direct) return direct;
	for (const content of Array.from(anchor.childNodes))
		if (
			isElement(content) &&
			content.namespaceURI === MC_NS &&
			content.localName === 'AlternateContent'
		)
			for (const branch of ['Choice', 'Fallback']) {
				const holder = firstNS(content, MC_NS, branch);
				const found = holder && firstNS(holder, ns, local);
				if (found) return found;
			}
	return undefined;
}

function relativeSize(anchor: XmlElement): DrawingRelativeSize | undefined {
	const width = anchorChild(anchor, 'sizeRelH', WP14_NS);
	const height = anchorChild(anchor, 'sizeRelV', WP14_NS);
	const widthFrom = width?.getAttribute('relativeFrom');
	const heightFrom = height?.getAttribute('relativeFrom');
	const fraction = (element: XmlElement | undefined, name: string) => {
		const value = firstNS(element, WP14_NS, name)?.textContent?.trim();
		const result =
			value && /^(?:\d+|\d+(?:\.\d+)?%)$/.test(value) ? parseOoxmlPercent(value) : undefined;
		return result !== undefined && result > 0 ? result : undefined;
	};
	const widthFraction = fraction(width, 'pctWidth');
	const heightFraction = fraction(height, 'pctHeight');
	const size: DrawingRelativeSize = {};
	if (
		isStRelFromH(widthFrom) &&
		widthFrom !== 'character' &&
		widthFrom !== 'column' &&
		widthFraction !== undefined
	)
		size.width = { from: widthFrom, fraction: widthFraction };
	if (
		isStRelFromV(heightFrom) &&
		heightFrom !== 'line' &&
		heightFrom !== 'paragraph' &&
		heightFraction !== undefined
	)
		size.height = { from: heightFrom, fraction: heightFraction };
	return size.width || size.height ? size : undefined;
}

/** `wp14:pctPos*Offset` (thousandths of a percent) as a percentage. */
function percentOffset(position: XmlElement | undefined, local: string): number | undefined {
	const text = firstNS(position, WP14_NS, local)?.textContent?.trim();
	return text && /^-?\d+$/.test(text) ? Number(text) / 1000 : undefined;
}

function descendantNS(
	parent: XmlElement | undefined,
	ns: string,
	local: string,
): XmlElement | undefined {
	if (!parent) return undefined;
	const queue: XmlElement[] = [parent];
	// The loop goes on with what is added to the list meanwhile.
	for (const node of queue) {
		for (const child of Array.from(node.childNodes)) {
			if (!isElement(child)) continue;
			if (child.namespaceURI === ns && child.localName === local) return child;
			queue.push(child);
		}
	}
	return undefined;
}
function emuToPx(value: string | null): number {
	const n = value ? Number(value) : NaN;
	return Number.isFinite(n) ? n / EMU_PER_PIXEL : 0;
}
function drawingSidePx(element: XmlElement | undefined, name: string): number | undefined {
	const value = element?.getAttribute(name);
	if (!value || !/^\d+$/.test(value)) return undefined;
	const emu = Number(value);
	if (!Number.isFinite(emu)) return undefined;
	// Some writers store a distance of -1 as the unsigned 4294967295 (with a VML fallback of
	// -3e-5 mm): Word reads it as a signed value, no clear space at all (3172).
	if (emu >= 2 ** 31) return 0;
	return emu / EMU_PER_PIXEL;
}
function drawingEffectExtent(drawing: XmlElement | undefined) {
	const extent = firstNS(drawing, WP_NS, 'effectExtent');
	return {
		left: drawingSidePx(extent, 'l') ?? 0,
		top: drawingSidePx(extent, 't') ?? 0,
		right: drawingSidePx(extent, 'r') ?? 0,
		bottom: drawingSidePx(extent, 'b') ?? 0,
	};
}
function resolvePicture(
	relId: string,
	context: DrawingContext,
): Pick<InlineImage, 'relId' | 'partName' | 'contentType'> | undefined {
	const rel = context.rels.get(relId);
	if (!rel || rel.mode === 'External') return undefined;
	const partName = resolveInternalTarget(rel.target);
	if (!context.mediaParts.has(partName)) return undefined;
	return {
		relId,
		partName,
		contentType: contentTypeForPart(context.contentTypes, partName) ?? guessContentType(partName),
	};
}
/** The untouched image behind a baked look, when a browser can draw from it again (not HD Photo). */
function pictureLayer(blip: XmlElement, context: DrawingContext): { layer?: DrawingPictureLayer } {
	const read = readPictureLayer(blip);
	const original = read && resolvePicture(read.relId, context);
	if (!original || !/^image\/(?:png|jpeg)$/i.test(original.contentType)) return {};
	const { partName, contentType } = original;
	return { layer: { ...read.settings, partName, contentType } };
}
/** The text of each paragraph in a `wps:txbx` text box, or undefined when the shape has none. */
function textBoxParagraphs(graphicData: XmlElement | undefined): string[] | undefined {
	const box = descendantNS(graphicData, WPS_NS, 'txbx');
	const content = descendantNS(box, W_NS, 'txbxContent');
	if (!content) return undefined;
	const paragraphs: string[] = [];
	const visit = (node: XmlElement) => {
		for (const child of Array.from(node.childNodes)) {
			if (!isElement(child)) continue;
			if (child.namespaceURI === W_NS && child.localName === 'p')
				paragraphs.push(
					Array.from(child.getElementsByTagNameNS(W_NS, 't'))
						.map((t) => t.textContent ?? '')
						.join(''),
				);
			else visit(child);
		}
	};
	visit(content);
	return paragraphs;
}
/**
 * A shape's `wps:txbx` content as real paragraphs and tables, whatever its preset or `txBox` flag,
 * with the anchor and insets of its `wps:bodyPr`.
 */
function textBoxContentForShape(
	wsp: XmlElement | undefined,
	context: DrawingContext,
	idPrefix: string,
): TextBoxContent | undefined {
	const box = firstNS(wsp, WPS_NS, 'txbx');
	const linked = firstNS(wsp, WPS_NS, 'linkedTxbx');
	const content = firstNS(box, W_NS, 'txbxContent');
	const blocks = (content && context.parseBlocks?.(content, idPrefix)) ?? [];
	const link = linked
		? chainLink(linked.getAttribute('id'), linked.getAttribute('seq'))
		: box?.hasAttribute('id')
			? chainLink(box.getAttribute('id'), '0')
			: undefined;
	if (!blocks.length && !link) return undefined;
	const body = parseDrawingBodyProperties(firstNS(wsp, WPS_NS, 'bodyPr'));
	return {
		blocks,
		...definedProps({
			anchor: body?.anchor,
			insetLeftEmu: body?.insetLeftEmu,
			insetTopEmu: body?.insetTopEmu,
			insetRightEmu: body?.insetRightEmu,
			insetBottomEmu: body?.insetBottomEmu,
			vertical: body?.vertical === 'horz' ? undefined : body?.vertical,
			wrap: body?.wrap === 'none' ? ('none' as const) : undefined,
			autofit: body?.autofit?.kind,
			textWarp: body?.textWarp?.preset === 'textNoShape' ? undefined : body?.textWarp,
		}),
		...(link ? { link } : {}),
	};
}
function textBoxContent(
	graphicData: XmlElement | undefined,
	context: DrawingContext,
	idPrefix: string,
): TextBoxContent | undefined {
	return textBoxContentForShape(shapeElement(graphicData), context, idPrefix);
}
/** A linked text box chain's id and a box's place in it, when both are whole numbers. */
function chainLink(id: string | null, seq: string | null): TextBoxContent['link'] {
	const chain = Number(id);
	const place = Number(seq);
	return id && Number.isInteger(chain) && Number.isInteger(place) && place >= 0
		? { id: chain, seq: place }
		: undefined;
}
/** A `pic:pic` inside a group or canvas, when its picture part resolves. */
function groupPicture(pic: XmlElement, context: DrawingContext): GroupPicture | undefined {
	const blip = descendantNS(pic, A_NS, 'blip');
	const relId = (blip && getR(blip, 'embed')) || undefined;
	const picture = relId ? resolvePicture(relId, context) : undefined;
	if (!picture) return undefined;
	const spPr = firstNS(pic, PICTURE_GRAPHIC_URI, 'spPr');
	const effects = parseDrawingEffects(firstNS(spPr, A_NS, 'effectLst'));
	const transform = readDrawingTransform(firstNS(spPr, A_NS, 'xfrm'));
	const altText = descendantNS(pic, PICTURE_GRAPHIC_URI, 'cNvPr')?.getAttribute('descr');
	return {
		...picture,
		...(blip?.parentNode
			? { pictureFill: parseDrawingPictureFill(blip.parentNode as XmlElement) }
			: {}),
		...(effects ? { effects } : {}),
		...readPictureLook(spPr),
		...(transform ? { transform } : {}),
		...(altText ? { altText } : {}),
	};
}

function unsupportedKindLabel(uri: string): string {
	if (uri === LOCKED_CANVAS_NS) return 'Locked canvas';
	if (uri === WPC_NS) return 'Drawing canvas';
	if (uri.includes('wordprocessingShape')) return 'Shape';
	if (uri.includes('/chart')) return 'Chart';
	if (uri.includes('/diagram')) return 'SmartArt';
	if (uri.includes('/oleObject') || uri.includes('/ole')) return 'Embedded object';
	return 'Drawing object';
}

/** Parses a `w:drawing` (inline or floating) element into an inline image model, or an honest placeholder. */
function parseModernDrawing(node: XmlElement, context: DrawingContext): InlineImage {
	const inline = firstNS(node, WP_NS, 'inline');
	const anchor = inline ?? firstNS(node, WP_NS, 'anchor');
	const extent = firstNS(anchor, WP_NS, 'extent');
	const docPr = firstNS(anchor, WP_NS, 'docPr');
	const widthPx = emuToPx(extent?.getAttribute('cx') ?? null);
	const heightPx = emuToPx(extent?.getAttribute('cy') ?? null);
	const altText = docPr?.getAttribute('descr') || undefined;
	const title = docPr?.getAttribute('title') || undefined;
	const drawingName = docPr?.getAttribute('name') || undefined;
	const decorative = isDecorative(docPr) || undefined;
	const hidden = ['1', 'true', 'on'].includes(docPr?.getAttribute('hidden') ?? '') || undefined;
	const anchored = Boolean(anchor && anchor !== inline) || undefined;
	const placement = anchored && anchor ? parsePlacement(anchor) : undefined;
	const graphicData = descendantNS(anchor, A_NS, 'graphicData');
	const uri = graphicData?.getAttribute('uri') ?? '';
	const blip = descendantNS(graphicData, A_NS, 'blip');
	const relId = (blip && getR(blip, 'embed')) || undefined;
	const picture = uri === PICTURE_GRAPHIC_URI && relId ? resolvePicture(relId, context) : undefined;
	const svgRelId = svgPictureRelationship(blip);
	const svg = picture && svgRelId ? resolvePicture(svgRelId, context) : undefined;
	const linkedPicture =
		uri === PICTURE_GRAPHIC_URI && !picture ? readLinkedPicture(blip, context.rels) : undefined;
	if (picture || linkedPicture) {
		const pic = descendantNS(graphicData, PICTURE_GRAPHIC_URI, 'pic');
		const picSpPr = firstNS(pic, PICTURE_GRAPHIC_URI, 'spPr');
		const transform = readDrawingTransform(firstNS(picSpPr, A_NS, 'xfrm'));
		// Word reserves an inline picture's effect extent (its border, glow, shadow) in the line.
		const extents = inline ? drawingEffectExtent(inline) : undefined;
		const inlineExtent =
			extents && (transform?.rotation || Object.values(extents).some(Boolean))
				? extents
				: undefined;
		const effects = parseDrawingEffects(firstNS(picSpPr, A_NS, 'effectLst'));
		const look = readPictureLook(picSpPr);
		// Not drawn around a linked picture, but written where one is moved or pasted. The order is
		// that of the run adapter, as the markup of an unchanged drawing is kept.
		const { frameFill, outline, geometry, picture3d } = look;
		if (!picture)
			return {
				relId: '',
				partName: '',
				contentType: 'application/octet-stream',
				widthPx,
				heightPx,
				...definedProps({ altText, title, drawingName, decorative, hidden, anchored }),
				...(transform ? { transform } : {}),
				...(inlineExtent ? { inlineEffectExtentPx: inlineExtent } : {}),
				...definedProps({ effects, frameFill, outline, geometry, picture3d }),
				unsupported: 'Linked picture',
				linkedPicture: linkedPicture!,
				...(placement ? { placement } : {}),
			};
		const webVideo = parseWebVideo(docPr ?? undefined);
		return {
			...picture,
			...(blip?.parentNode
				? {
						pictureFill: {
							...parseDrawingPictureFill(blip.parentNode as XmlElement),
							...pictureLayer(blip, context),
						},
					}
				: {}),
			...(effects ? { effects } : {}),
			...look,
			...(transform ? { transform } : {}),
			...(inlineExtent ? { inlineEffectExtentPx: inlineExtent } : {}),
			widthPx,
			heightPx,
			...definedProps({ altText, title, drawingName, decorative, hidden, anchored }),
			...(placement ? { placement } : {}),
			...(svg ? { svgPartName: svg.partName } : {}),
			...(webVideo ? { webVideo } : {}),
		};
	}
	if (graphicData && uri === MODEL3D_URI) {
		const { payload, unsupported, ...preview } = model3dDrawing(graphicData, context);
		return {
			...preview,
			widthPx,
			heightPx,
			...definedProps({ altText, title, drawingName, decorative, hidden, anchored }),
			...definedProps({ unsupported, payload }),
			...(placement ? { placement } : {}),
		};
	}
	if (graphicData && uri === WORD_INK_GRAPHIC_URI)
		return {
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx,
			heightPx,
			...definedProps({ altText, title, drawingName, decorative, hidden, anchored }),
			unsupported: 'Ink',
			...(placement ? { placement } : {}),
			ink: parseInkGraphic(graphicData, context.rels, widthPx, heightPx),
		};
	const diagram =
		uri === DIAGRAM_GRAPHIC_URI && graphicData
			? parseDiagramGraphic(graphicData, extent, docPr, context.rels, Boolean(anchored))
			: undefined;
	const chart =
		(uri === CHART_GRAPHIC_URI || uri === CHARTEX_GRAPHIC_URI) && graphicData
			? parseChartGraphic(graphicData, docPr, context.rels, Boolean(anchored))
			: undefined;
	const isShapeGraphic = uri.includes('wordprocessingShape');
	const isGroupGraphic =
		uri.includes('wordprocessingGroup') || uri === WPC_NS || uri === LOCKED_CANVAS_NS;
	const shape = isShapeGraphic
		? parseShape(graphicData)
		: isGroupGraphic
			? parseGroupShape(
					graphicData,
					context.rels,
					(wsp, childId) =>
						textBoxContentForShape(
							wsp,
							context,
							`txbx${docPr?.getAttribute('id') ?? ''}-${childId}-`,
						),
					(pic) => groupPicture(pic, context),
					{ widthPx, heightPx },
				)
			: undefined;
	// A text box (`txBox="1"`) is drawn through its frame like any shape and edited as a text box.
	const textBox =
		isShapeGraphic && (!shape || isTextBoxShape(graphicData))
			? textBoxParagraphs(graphicData)
			: undefined;
	const richText = isShapeGraphic
		? textBoxContent(graphicData, context, `txbx${docPr?.getAttribute('id') ?? ''}-`)
		: undefined;
	const wordArt = richText && readWordArtStyle(graphicData);
	const effectExtent =
		isShapeGraphic || isGroupGraphic ? firstNS(inline, WP_NS, 'effectExtent') : undefined;
	const edge = (name: string) => emuToPx(effectExtent?.getAttribute(name) ?? null);
	const inlineEffectExtentPx = {
		left: edge('l'),
		top: edge('t'),
		right: edge('r'),
		bottom: edge('b'),
	};
	return {
		relId: relId ?? '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx,
		heightPx,
		...(Object.values(inlineEffectExtentPx).some(Boolean) ? { inlineEffectExtentPx } : {}),
		...definedProps({ altText, title, drawingName, decorative, hidden, anchored }),
		unsupported: textBox ? 'Text box' : unsupportedKindLabel(uri),
		...(diagram ? { diagram } : {}),
		...(chart ? { chart } : {}),
		...(shape ? { shape } : {}),
		...(inline && shape?.lockedCanvas ? { inlineEffectExtentPx: drawingEffectExtent(inline) } : {}),
		...((diagram || shape || chart) && placement ? { placement } : {}),
		...(textBox ? { textBoxText: textBox } : {}),
		...(textBox && isSimpleTextBox(graphicData, Boolean(anchored))
			? { textBoxEditable: true, textBoxBorder: textBoxHasBorder(graphicData) }
			: {}),
		// Last, as the editor's run adapter writes it: an unchanged drawing is compared by JSON.
		...(richText ? { textBoxContent: wordArt ? { ...richText, wordArt } : richText } : {}),
	};
}

const WRAPS: [string, PicturePlacement['wrap']][] = [
	['wrapSquare', 'square'],
	['wrapTight', 'tight'],
	['wrapThrough', 'through'],
	['wrapTopAndBottom', 'topAndBottom'],
	['wrapNone', 'none'],
];

/**
 * The wrap polygon Word follows. An unedited one (`edited="0"`, the outline Word traced itself)
 * counts as much as an edited one: Word 16 wraps text the same around both (R-polygone-non-edite).
 */
function authoredWrapVertices(wrap: XmlElement | undefined) {
	const polygon = firstNS(wrap, WP_NS, 'wrapPolygon');
	if (!polygon) return undefined;
	const start = firstNS(polygon, WP_NS, 'start');
	if (!start) return undefined;
	const ends = Array.from(polygon.childNodes).filter(
		(node): node is XmlElement =>
			isElement(node) && node.namespaceURI === WP_NS && node.localName === 'lineTo',
	);
	const vertices = [];
	for (const vertex of [start, ...ends]) {
		const x = Number(vertex.getAttribute('x')?.trim() || NaN);
		const y = Number(vertex.getAttribute('y')?.trim() || NaN);
		if (!Number.isSafeInteger(x) || !Number.isSafeInteger(y)) return undefined;
		// MS-OI29500 20.4.2.9: Word uses a fixed 21,600-by-21,600 coordinate space.
		vertices.push({ x: x / 21600, y: y / 21600 });
	}
	return vertices.length >= 3 ? vertices : undefined;
}

/**
 * `simplePos="1"` as Word 16 lays it out: it ignores the `wp:simplePos` coordinates and every
 * `posOffset` or percentage, and places the drawing 31.5 pt left of and 37.4 pt above the origin its
 * `positionH`/`positionV` name; only a page-relative axis paired with a non-page one keeps a zero
 * offset. Alignments still apply. Measured from Word 16 PDF exports of 22 variants.
 */
function simplePosition(placement: PicturePlacement): void {
	const pageH = placement.relativeFrom === 'page';
	const pageV = placement.relativeFromV === 'page';
	delete placement.offsetXPercent;
	delete placement.offsetYPercent;
	if (!placement.align) placement.offsetXPx = pageH && !pageV ? 0 : -42;
	if (!placement.alignV) placement.offsetYPx = pageV && !pageH ? 0 : (-37.4 * 4) / 3;
}

/** Wrapping and position of a floating `wp:anchor` picture. */
function parsePlacement(anchor: XmlElement): PicturePlacement {
	const wrap = WRAPS.find(([local]) => firstNS(anchor, WP_NS, local))?.[1] ?? 'none';
	const placement: PicturePlacement = { wrap, truncateOffsetsToTwips: true };
	const size = relativeSize(anchor);
	if (size) placement.relativeSize = size;
	const wrapElement = WRAPS.map(([local]) => firstNS(anchor, WP_NS, local)).find(Boolean);
	const wrapText = wrapElement?.getAttribute('wrapText');
	if (
		wrapText === 'bothSides' ||
		wrapText === 'left' ||
		wrapText === 'right' ||
		wrapText === 'largest'
	)
		placement.wrapText = wrapText;
	const height = anchor.getAttribute('relativeHeight');
	if (height && /^\d{1,10}$/.test(height) && Number(height) <= 0xffffffff)
		placement.relativeHeight = Number(height);
	if (/^(1|true|on)$/.test(anchor.getAttribute('behindDoc') ?? '')) placement.behindText = true;
	if (/^(0|false|off)$/.test(anchor.getAttribute('layoutInCell') ?? ''))
		placement.layoutInCell = false;
	if (/^(0|false|off)$/.test(anchor.getAttribute('allowOverlap') ?? ''))
		placement.allowOverlap = false;
	const positionH = anchorChild(anchor, 'positionH');
	const relativeFrom = enumValue(
		isStRelFromH,
		positionH?.getAttribute('relativeFrom'),
		'wp:positionH/@relativeFrom',
	);
	if (relativeFrom) placement.relativeFrom = relativeFrom;
	const align = firstNS(positionH, WP_NS, 'align')?.textContent?.trim();
	if (
		align === 'left' ||
		align === 'center' ||
		align === 'right' ||
		align === 'inside' ||
		align === 'outside'
	)
		placement.align = align;
	const offset = firstNS(positionH, WP_NS, 'posOffset')?.textContent?.trim();
	if (offset && /^-?\d+$/.test(offset)) placement.offsetXPx = emuToPx(offset);
	const percentX = percentOffset(positionH, 'pctPosHOffset');
	if (percentX !== undefined) placement.offsetXPercent = percentX;
	const positionV = anchorChild(anchor, 'positionV');
	const relativeFromV = enumValue(
		isStRelFromV,
		positionV?.getAttribute('relativeFrom'),
		'wp:positionV/@relativeFrom',
	);
	if (relativeFromV) placement.relativeFromV = relativeFromV;
	const alignV = firstNS(positionV, WP_NS, 'align')?.textContent?.trim();
	if (
		alignV === 'top' ||
		alignV === 'center' ||
		alignV === 'bottom' ||
		alignV === 'inside' ||
		alignV === 'outside'
	)
		placement.alignV = alignV;
	const offsetV = firstNS(positionV, WP_NS, 'posOffset')?.textContent?.trim();
	if (offsetV && /^-?\d+$/.test(offsetV)) placement.offsetYPx = emuToPx(offsetV);
	const percentY = percentOffset(positionV, 'pctPosVOffset');
	if (percentY !== undefined) placement.offsetYPercent = percentY;
	if (/^(1|true|on)$/.test(anchor.getAttribute('simplePos') ?? '')) simplePosition(placement);
	const effects = drawingEffectExtent(anchor);
	if (effects.left || effects.top || effects.right || effects.bottom)
		placement.effectExtentPx = effects;
	if (wrap !== 'none') {
		const top =
			(drawingSidePx(wrapElement, 'distT') ?? drawingSidePx(anchor, 'distT') ?? 0) + effects.top;
		const bottom =
			(drawingSidePx(wrapElement, 'distB') ?? drawingSidePx(anchor, 'distB') ?? 0) + effects.bottom;
		if (top || bottom) placement.wrapVerticalPx = { top, bottom };
	}
	// Text keeps `distL`/`distR` plus the `wp:effectExtent` margins clear of a wrapping object.
	if (wrap !== 'none' && wrap !== 'topAndBottom') {
		const left = drawingSidePx(anchor, 'distL');
		const right = drawingSidePx(anchor, 'distR');
		if (left !== undefined || right !== undefined || effects.left || effects.right)
			placement.wrapSidesPx = {
				left: (left ?? DEFAULT_WRAP_DISTANCE_PX) + effects.left,
				right: (right ?? DEFAULT_WRAP_DISTANCE_PX) + effects.right,
			};
		const vertices =
			wrap === 'tight' || wrap === 'through' ? authoredWrapVertices(wrapElement) : undefined;
		if (vertices)
			placement.wrapPolygon = {
				vertices,
				leftPx: left ?? DEFAULT_WRAP_DISTANCE_PX,
				rightPx: right ?? DEFAULT_WRAP_DISTANCE_PX,
				...(/^(1|true|on)$/.test(
					firstNS(wrapElement, WP_NS, 'wrapPolygon')?.getAttribute('edited') ?? '',
				)
					? {}
					: { traced: true }),
			};
	}
	return placement;
}

const O_NS = 'urn:schemas-microsoft-com:office:office';

/** A VML `v:rect` that Word's Horizontal Line command writes (`o:hr="t"`). */
function parseHorizontalRule(node: XmlElement): HorizontalRule | undefined {
	const rect = firstNS(node, VML_NS, 'rect');
	if (!rect || rect.getAttributeNS(O_NS, 'hr') !== 't') return undefined;
	const style = rect.getAttribute('style') ?? '';
	const height = /height:\s*([\d.]+)(pt|px|in|cm|mm)?/i.exec(style);
	const unit = { pt: 4 / 3, px: 1, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 };
	const heightPx = height
		? Number(height[1]) * unit[(height[2]?.toLowerCase() ?? 'pt') as keyof typeof unit]
		: 2;
	const percent = Number(rect.getAttributeNS(O_NS, 'hrpct'));
	const align = rect.getAttributeNS(O_NS, 'hralign');
	return {
		heightPx,
		color: rect.getAttribute('fillcolor')?.split(/\s/)[0] || '#ffffff',
		fraction: percent > 0 ? Math.min(1, percent / 1000) : 1,
		align: align === 'left' || align === 'right' ? align : 'center',
		shaded: rect.getAttributeNS(O_NS, 'hrnoshade') !== 't',
	};
}

/** Best-effort parse of a legacy VML `w:pict` picture (`v:shape/v:imagedata`). */
function parseVmlPicture(node: XmlElement, context: DrawingContext): InlineImage {
	const horizontalRule = parseHorizontalRule(node);
	if (horizontalRule)
		return {
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx: 0,
			heightPx: horizontalRule.heightPx,
			horizontalRule,
			unsupported: 'Horizontal line',
		};
	const resolve = (id: string) => resolvePicture(id, context);
	// A descendant bitmap is only one member. Taking it as the whole w:pict
	// loses the group's coordinate space and hides every sibling story.
	if (firstNS(node, VML_NS, 'group')) {
		return (
			parseVmlTextBox(node, context, resolve) ?? {
				relId: '',
				partName: '',
				contentType: '',
				widthPx: 0,
				heightPx: 0,
				unsupported: 'Legacy VML drawing group',
			}
		);
	}
	const shape = vmlPictureShape(node);
	const imagedata = vmlImageData(shape);
	const watermark = parseWatermarkShape(shape ?? undefined);
	if (watermark) return watermark;
	const pictureWatermark = parsePictureWatermarkShape(shape ?? undefined, (relId) =>
		resolvePicture(relId, context),
	);
	if (pictureWatermark) return pictureWatermark;
	const relId = vmlImageId(imagedata);
	const picture = relId ? resolvePicture(relId, context) : undefined;
	const floating = picture && shape && vmlFloat(shape);
	const style = parseCssDeclarations(shape?.getAttribute('style') ?? '');
	const dimension = (edge: 'width' | 'height') => {
		const value = style.get(edge)?.toLowerCase();
		const px = Math.max(0, vmlLengthPx(value));
		// Unitless dimensions of unresolved VML shapes can be local shape coordinates.
		if (!picture) return value?.endsWith('pt') ? Math.round(px) : 0;
		return px;
	};
	const widthPx = dimension('width');
	const heightPx = dimension('height');
	const signatureLine = parseSignatureLineShape(shape ?? undefined);
	if (picture && shape && firstNS(shape, VML_NS, 'textbox')) {
		const frame = parseVmlTextBox(node, context, resolve);
		if (frame) return frame;
	}
	if (picture && shape && imagedata) {
		const transform = vmlTransform(shape);
		const altText = shape.getAttribute('alt');
		const title = imagedata.getAttributeNS(O_NS, 'title') || imagedata.getAttribute('title');
		const pictureFill = vmlPictureFill(imagedata);
		return {
			...picture,
			widthPx,
			heightPx,
			// Word 16 still displays inline pictures styled with visibility:hidden.
			...(floating && !signatureLine && isVmlHidden(style) && { hidden: true as const }),
			...floating,
			...(altText && { altText }),
			...(title && { title }),
			...(Object.keys(transform).length && { transform }),
			...(shape.localName === 'oval' && { geometry: { preset: 'ellipse' } }),
			...(!signatureLine && { vmlPicture: true as const }),
			...(!signatureLine || pictureFill.crop || pictureFill.effects ? { pictureFill } : {}),
			...(signatureLine ? { signatureLine } : {}),
		};
	}
	const box = parseVmlTextBox(node, context, resolve);
	if (box) return box;
	const line = parseVmlLine(node);
	if (line) return line;
	const legacy = parseVmlLegacyInk(shape, widthPx, heightPx);
	if (legacy) return legacy;
	const absoluteShape = parseVmlAbsoluteShape(node);
	if (absoluteShape) return absoluteShape;
	return {
		relId: relId ?? '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx,
		heightPx,
		unsupported: 'Legacy VML drawing',
	};
}

/**
 * Legacy VML ink (`o:ink`), drawn read only from its shape's path and kept as read on save. Key
 * order is the run adapter's: an unchanged drawing is compared by JSON.
 */
function parseVmlLegacyInk(
	shape: XmlElement | undefined,
	widthPx: number,
	heightPx: number,
): InlineImage | undefined {
	const float = shape && vmlFloat(shape);
	const width = float?.widthPx ?? widthPx;
	const height = float?.heightPx ?? heightPx;
	const legacyInk = parseVmlInk(shape, width, height);
	if (!legacyInk) return undefined;
	return {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx: width,
		heightPx: height,
		...(float ? { anchored: true as const, vmlFloat: true as const } : {}),
		unsupported: 'Legacy ink',
		legacyInk,
		...(float?.placement ? { placement: float.placement } : {}),
	};
}

/** Parses a run's modern drawing, VML picture or embedded object's icon. */
export function parseDrawing(node: XmlElement, context: DrawingContext): InlineImage {
	if (isOleDrawing(node)) return parseOleDrawing(node, context);
	return node.localName === 'pict'
		? parseVmlPicture(node, context)
		: parseModernDrawing(node, context);
}
