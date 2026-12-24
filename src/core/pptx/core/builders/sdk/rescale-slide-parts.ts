/**
 * Slides, layouts and masters of one slide size on slides of another, in their package markup:
 * everything is scaled by one factor and centred, the Ensure Fit rule of Design > Slide Size.
 *
 * PowerPoint scales neither text nor lines with a group, so their sizes are scaled wherever they
 * are, while only the outer frame of a group is moved. Sizes that Office takes as defaults (18 pt
 * text, the insets of a text box or table cell) are written out where nothing else gives them.
 * A line whose width comes from the theme keeps it, and so do chart texts without a size.
 */
import type JSZip from 'jszip';
import { buildXml, elements, NS, parseXml, type XmlElement } from '../../../../xml/index';
import { normalizeNamespaceUri } from '../../../../xml/strict-namespace-map';
import { fitSlideSize, type SlideSizeFit } from '../../utils/slide-size-fit';

const PARAGRAPH = ['marL', 'marR', 'indent', 'defTabSz'];
const RUN = ['sz', 'spc', 'kern'];
const LINE = ['w'];
const SHADOW = ['blurRad', 'dist'];
const LEVELS = [1, 2, 3, 4, 5, 6, 7, 8, 9];

/** The lengths and font sizes DrawingML elements hold, apart from frames. */
const SCALED = new Map<string, readonly string[]>([
	...['ln', 'lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr', 'uLn'].map(
		(name) => [name, LINE] as const,
	),
	...['rPr', 'defRPr', 'endParaRPr'].map((name) => [name, RUN] as const),
	...['pPr', 'defPPr', ...LEVELS.map((level) => `lvl${level}pPr`)].map(
		(name) => [name, PARAGRAPH] as const,
	),
	...['outerShdw', 'innerShdw', 'prstShdw', 'reflection'].map((name) => [name, SHADOW] as const),
	...['glow', 'softEdge', 'blur'].map((name) => [name, ['rad']] as const),
	...['bevelT', 'bevelB'].map((name) => [name, ['w', 'h']] as const),
	['tab', ['pos']],
	['spcPts', ['val']],
	['buSzPts', ['val']],
	['bodyPr', ['lIns', 'tIns', 'rIns', 'bIns', 'spcCol']],
	['tcPr', ['marL', 'marR', 'marT', 'marB']],
	['gridCol', ['w']],
	['tr', ['h']],
	['tile', ['tx', 'ty', 'sx', 'sy']],
	['sp3d', ['z', 'extrusionH', 'contourW']],
]);
const BODY_INSETS = { lIns: 91440, tIns: 45720, rIns: 91440, bIns: 45720 };
const CELL_MARGINS = { marL: 91440, marR: 91440, marT: 45720, marB: 45720 };
const DEFAULT_FONT_SIZE = 1800;
/** A cheap look for the parts {@link rescale} changes, before one is parsed. */
const ROOTS = /<(?:\w+:)?(?:sld|sldLayout|sldMaster|drawing|chartSpace|userShapes|dataModel)[\s>]/;

const isDrawing = (node: XmlElement) => normalizeNamespaceUri(node.namespaceURI ?? '') === NS.a;
const child = (parent: XmlElement | undefined, name: string) =>
	parent && elements(parent).find((node) => node.localName === name);
const descendants = (root: XmlElement, name: string) =>
	Array.from(root.getElementsByTagNameNS('*', name));

/** A number, whole or a percentage, times `factor`; anything else as it is. */
function scaled(text: string, factor: number, offset = 0): string {
	const percent = text.endsWith('%');
	const value = Number(percent ? text.slice(0, -1) : text);
	if (!text.trim() || !Number.isFinite(value)) return text;
	const result = value * factor + offset;
	return percent ? `${Number(result.toFixed(3))}%` : String(Math.round(result));
}

function scaleAttribute(node: XmlElement, name: string, factor: number, offset = 0): void {
	const value = node.getAttribute(name);
	if (value !== null && node.hasAttribute(name))
		node.setAttribute(name, scaled(value, factor, offset));
}

function scaleSizes(root: XmlElement, scale: number): void {
	for (const node of Array.from(root.getElementsByTagNameNS('*', '*'))) {
		const names = SCALED.get(node.localName ?? '');
		if (!names || !isDrawing(node)) continue;
		for (const name of names) scaleAttribute(node, name, scale);
		// ST_TextFontSize: 1 to 4000 points.
		const size = names === RUN && node.getAttribute('sz');
		if (size && Number.isFinite(Number(size)))
			node.setAttribute('sz', String(Math.min(400000, Math.max(100, Number(size)))));
	}
}

function placeFrame(frame: XmlElement | undefined, fit: SlideSizeFit): void {
	const offset = child(frame, 'off');
	const extent = child(frame, 'ext');
	if (offset) {
		scaleAttribute(offset, 'x', fit.scale, fit.offsetX);
		scaleAttribute(offset, 'y', fit.scale, fit.offsetY);
	}
	if (extent) {
		scaleAttribute(extent, 'cx', fit.scale);
		scaleAttribute(extent, 'cy', fit.scale);
	}
}

/** Moves the objects of a shape tree. Those of a group follow the frame of the group. */
function placeShapes(tree: XmlElement, fit: SlideSizeFit): void {
	for (const node of elements(tree)) {
		switch (node.localName) {
			case 'AlternateContent':
				for (const branch of elements(node)) placeShapes(branch, fit);
				break;
			case 'grpSp':
				placeFrame(child(child(node, 'grpSpPr'), 'xfrm'), fit);
				break;
			case 'graphicFrame': {
				placeFrame(child(node, 'xfrm'), fit);
				// The picture of an OLE object repeats the frame; a 3D model and a zoom keep their
				// size in a frame of their own.
				for (const ole of descendants(node, 'oleObj'))
					for (const picture of descendants(ole, 'pic'))
						placeFrame(child(child(picture, 'spPr'), 'xfrm'), fit);
				const own = { scale: fit.scale, offsetX: 0, offsetY: 0 };
				for (const holder of [...descendants(node, 'model3d'), ...descendants(node, 'zmPr')])
					placeFrame(child(child(holder, 'spPr'), 'xfrm'), own);
				break;
			}
			default:
				placeFrame(child(child(node, 'spPr'), 'xfrm') ?? child(node, 'xfrm'), fit);
				placeFrame(child(node, 'txXfrm'), fit);
		}
	}
}

/** Paths and points of a motion are fractions of the slide, whose sides change unequally. */
function scaleMotions(root: XmlElement, factorX: number, factorY: number): void {
	for (const motion of descendants(root, 'animMotion')) {
		const path = motion.getAttribute('path');
		if (path) {
			let index = 0;
			motion.setAttribute(
				'path',
				path.replace(/[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|[a-z]/gi, (token) => {
					if (/^[a-z]$/i.test(token)) {
						index = 0;
						return token;
					}
					const factor = index++ % 2 ? factorY : factorX;
					return String(Number((Number(token) * factor).toFixed(6)));
				}),
			);
		}
		for (const point of elements(motion)) {
			if (!['by', 'from', 'to', 'rCtr'].includes(point.localName ?? '')) continue;
			scaleAttribute(point, 'x', factorX);
			scaleAttribute(point, 'y', factorY);
		}
	}
}

function levelSize(style: XmlElement | undefined, level: number): number | undefined {
	for (const name of [`lvl${level}pPr`, 'defPPr']) {
		const size = Number(child(child(style, name), 'defRPr')?.getAttribute('sz') ?? Number.NaN);
		if (size > 0) return size;
	}
	return undefined;
}

/** Writes the font size on the runs of a text body that gives none itself. */
function writeDefaultSizes(body: XmlElement, defaults: XmlElement | undefined): void {
	const own = child(body, 'lstStyle');
	for (const paragraph of elements(body).filter(({ localName }) => localName === 'p')) {
		const level = Number(child(paragraph, 'pPr')?.getAttribute('lvl') ?? 0) + 1;
		if (levelSize(own, level) !== undefined) continue;
		const size = String(levelSize(defaults, level) ?? DEFAULT_FONT_SIZE);
		const runs = elements(paragraph).filter(({ localName }) =>
			['r', 'fld', 'br'].includes(localName ?? ''),
		);
		const make = (name: string) =>
			paragraph.ownerDocument!.createElementNS(
				paragraph.namespaceURI,
				paragraph.prefix ? `${paragraph.prefix}:${name}` : name,
			);
		const properties = runs.map((run) => {
			let node = child(run, 'rPr');
			if (!node) run.insertBefore((node = make('rPr')), run.firstChild);
			return node;
		});
		const end = child(paragraph, 'endParaRPr');
		if (end) properties.push(end);
		else if (!runs.length) properties.push(paragraph.appendChild(make('endParaRPr')));
		for (const node of properties) if (!node.hasAttribute('sz')) node.setAttribute('sz', size);
	}
}

function writeMissing(node: XmlElement | undefined, values: Record<string, number>): void {
	if (!node) return;
	for (const [name, value] of Object.entries(values))
		if (!node.hasAttribute(name)) node.setAttribute(name, String(value));
}

/** Writes out the sizes Office assumes, for {@link scaleSizes} to scale. */
function writeDefaults(root: XmlElement, defaults: XmlElement | undefined): void {
	for (const shape of descendants(root, 'sp')) {
		const body = child(shape, 'txBody');
		if (!body) continue;
		const placeholder = child(child(child(shape, 'nvSpPr'), 'nvPr'), 'ph');
		// A placeholder takes both from its layout and master.
		if (!placeholder) writeDefaultSizes(body, defaults);
		if (!placeholder || root.localName === 'sldMaster')
			writeMissing(child(body, 'bodyPr'), BODY_INSETS);
	}
	for (const cell of descendants(root, 'tc')) {
		if (!isDrawing(cell)) continue;
		const body = child(cell, 'txBody');
		if (body) writeDefaultSizes(body, defaults);
		let properties = child(cell, 'tcPr');
		if (!properties) {
			properties = cell.ownerDocument!.createElementNS(
				cell.namespaceURI,
				cell.prefix ? `${cell.prefix}:tcPr` : 'tcPr',
			);
			cell.insertBefore(properties, child(cell, 'extLst') ?? null);
		}
		writeMissing(properties, CELL_MARGINS);
	}
}

interface Rescale {
	readonly fit: SlideSizeFit;
	/** How a fraction of the old slide's width and height reads on the new one. */
	readonly fractionX: number;
	readonly fractionY: number;
	/** `p:defaultTextStyle` of the deck the parts come from. */
	readonly defaultTextStyle?: XmlElement | undefined;
}

/** Whether the markup under `root` was changed. Notes, themes and other parts never are. */
function rescale(root: XmlElement, options: Rescale): boolean {
	const { fit } = options;
	switch (root.localName) {
		case 'sld':
		case 'sldLayout':
		case 'sldMaster': {
			const tree = child(child(root, 'cSld'), 'spTree');
			if (tree) placeShapes(tree, fit);
			scaleMotions(root, options.fractionX, options.fractionY);
			if (fit.scale !== 1) {
				writeDefaults(root, options.defaultTextStyle);
				scaleSizes(root, fit.scale);
			}
			return true;
		}
		// The drawing of a SmartArt graphic: shapes measured from its own frame.
		case 'drawing': {
			const tree = child(root, 'spTree');
			if (!tree || fit.scale === 1) return false;
			placeShapes(tree, { scale: fit.scale, offsetX: 0, offsetY: 0 });
			scaleSizes(root, fit.scale);
			return true;
		}
		case 'chartSpace':
		case 'userShapes':
		case 'dataModel':
			if (fit.scale !== 1) scaleSizes(root, fit.scale);
			return fit.scale !== 1;
		default:
			return false;
	}
}

/** A slide size in EMU. */
export interface SlideSize {
	readonly width: number;
	readonly height: number;
}

/**
 * Rescales the slides, layouts, masters, charts and SmartArt among `parts` of `zip` from a slide
 * of one size to another: by one factor, and centred. `defaultTextStyle` is the
 * `p:defaultTextStyle` of the deck the parts come from.
 */
export async function rescaleSlideParts(
	zip: JSZip,
	parts: Iterable<string>,
	from: SlideSize,
	to: SlideSize,
	defaultTextStyle?: XmlElement,
): Promise<void> {
	const fit = fitSlideSize(from, to, 'ensureFit');
	const options: Rescale = {
		fit,
		fractionX: (from.width * fit.scale) / to.width,
		fractionY: (from.height * fit.scale) / to.height,
		defaultTextStyle,
	};
	for (const part of new Set(parts)) {
		if (!/\.xml$/i.test(part)) continue;
		const xml = await zip.file(part)?.async('string');
		if (!xml || !ROOTS.test(xml)) continue;
		const document = parseXml(xml);
		if (rescale(document.documentElement, options)) zip.file(part, buildXml(document));
	}
}
