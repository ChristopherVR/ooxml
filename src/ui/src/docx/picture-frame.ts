// A picture drawn in its frame (`pictureFrameSvg` in the core): the frame's outline shape, border,
// shadow, glow, soft edge and reflection, filled with the picture's own paint (its bytes, crop and
// colour effects, `picturePaint`). Print Layout and the editing surface both draw pictures here.
import { imageContentType, type DrawingFill } from 'ooxml-core/drawingml';
import { docxPartOfHref, type InlineImage, type PicturePlacement } from 'ooxml-core/docx';
import { dispatchDocumentError } from './editor-host';
import { pageAnchorOf } from './page-anchor-plugin';
import { pictureFloatStyle } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { picturePaint } from '../picture-paint';

let serial = 0;

type Picture3dModule = typeof import('./picture-3d');
let picture3dModule: Picture3dModule | undefined;
let picture3dLoading: Promise<Picture3dModule> | undefined;

/**
 * Bevels and cameras load with the first picture that has them; until then, and when they cannot
 * load, the picture is drawn flat. The document keeps its 3-D either way, and a later draw of such
 * a picture tries again.
 */
function draw3d(
	svg: SVGSVGElement,
	picture3d: InlineImage['picture3d'],
	width: number,
	height: number,
): void {
	if (!picture3d) return;
	if (picture3dModule) return picture3dModule.applyPicture3d(svg, picture3d, width, height);
	picture3dLoading ??= import('./picture-3d').then((module) => (picture3dModule = module));
	picture3dLoading.then(
		(module) => module.applyPicture3d(svg, picture3d, width, height),
		(cause: unknown) => {
			const first = picture3dLoading !== undefined;
			picture3dLoading = undefined;
			const root = svg.getRootNode();
			if (first && root instanceof ShadowRoot)
				dispatchDocumentError(root.host as HTMLElement, cause);
		},
	);
}

/**
 * The frame `markup` (whose ids start with `idPrefix`) as an `<svg>` in `doc`, with its ids made
 * unique and its picture paint defined from `fill` and `url`; undefined when it does not parse.
 */
export function pictureFrameElement(
	doc: Document,
	markup: string,
	idPrefix: string,
	fill: Extract<DrawingFill, { kind: 'picture' }> | undefined,
	url: string,
	width: number,
	height: number,
	picture3d?: InlineImage['picture3d'],
): SVGSVGElement | undefined {
	const unique = `${idPrefix}-${++serial}`;
	const parsed = new DOMParser().parseFromString(
		markup.split(idPrefix).join(unique),
		'image/svg+xml',
	).documentElement;
	if (parsed.localName !== 'svg' || parsed.querySelector('parsererror')) return undefined;
	const svg = doc.importNode(parsed, true) as unknown as SVGSVGElement;
	const ns = 'http://www.w3.org/2000/svg';
	const defs =
		svg.querySelector('defs') ?? svg.insertBefore(doc.createElementNS(ns, 'defs'), svg.firstChild);
	const { paint } = picturePaint(doc, defs as SVGDefsElement, fill ?? { kind: 'picture' }, url, {
		width,
		height,
	});
	for (const path of svg.querySelectorAll('[data-picture-fill]')) path.setAttribute('fill', paint);
	svg.style.width = '100%';
	svg.style.height = '100%';
	svg.classList.add('dve-picture-frame');
	draw3d(svg, picture3d, width, height);
	return svg;
}

const FLOAT_PROPERTIES = [
	'left',
	'top',
	'margin-left',
	'margin-right',
	'margin-top',
	'margin-bottom',
	'shape-outside',
	'shape-margin',
] as const;

/** The room Word keeps around an inline picture for its border and effects (`wp:effectExtent`). */
function effectExtentStyle(value: unknown): Record<string, string> {
	if (typeof value !== 'string') return {};
	try {
		const extent = JSON.parse(value) as Partial<
			Record<'left' | 'top' | 'right' | 'bottom', number>
		>;
		const style: Record<string, string> = {};
		for (const side of ['left', 'top', 'right', 'bottom'] as const) {
			const px = extent[side];
			if (typeof px === 'number' && Number.isFinite(px) && px) style[`margin-${side}`] = `${px}px`;
		}
		return style;
	} catch {
		return {};
	}
}

/**
 * Places a picture's frame on the editing surface: in line (with the room Word keeps for its
 * border and effects), or where its anchor puts it (`pictureFloatStyle`), in front of or behind
 * the text. A floating shape or text box is placed the same way, with its own `base` classes.
 */
export function placePicture(
	dom: HTMLElement,
	node: ProseMirrorNode,
	base: readonly string[] = ['dve-picture'],
): void {
	const float = node.attrs.anchored
		? (pictureFloatStyle(node.attrs.placement, Number(node.attrs.widthPx)) ?? {
				classes: [],
				style: {},
			})
		: {
				classes: [],
				style: base.includes('dve-picture')
					? effectExtentStyle(node.attrs.inlineEffectExtentPx)
					: {},
			};
	dom.className = [...base, ...float.classes].filter(Boolean).join(' ');
	// A wrapping change (or a move to in line) drops the old position.
	for (const name of FLOAT_PROPERTIES) dom.style.removeProperty(name);
	for (const [name, value] of Object.entries(float.style)) dom.style.setProperty(name, value);
	// Against the page or its margins: the page-anchor plugin sets its top from its page.
	const placement = node.attrs.anchored ? parsePlacement(node.attrs.placement) : undefined;
	const anchor = placement && pageAnchorOf(placement, Number(node.attrs.heightPx));
	if (anchor) dom.dataset.pageAnchor = JSON.stringify(anchor);
	else delete dom.dataset.pageAnchor;
}

function parsePlacement(value: unknown): PicturePlacement | undefined {
	if (typeof value !== 'string') return undefined;
	try {
		return JSON.parse(value) as PicturePlacement;
	} catch {
		return undefined;
	}
}

/**
 * Points the pictures of a group or drawing canvas painted by the core (`href="docx-part:..."`) at
 * their bytes through `url`; a picture without bytes loses its `href` and draws nothing.
 */
export function resolvePictureParts(
	svg: Element,
	url: ((partName: string, contentType: string) => string | undefined) | undefined,
): void {
	for (const image of Array.from(svg.getElementsByTagName('image'))) {
		const part = docxPartOfHref(image.getAttribute('href') ?? '');
		if (part === undefined) continue;
		const source = url?.(part, imageContentType(part));
		if (source) image.setAttribute('href', source);
		else image.removeAttribute('href');
	}
}
