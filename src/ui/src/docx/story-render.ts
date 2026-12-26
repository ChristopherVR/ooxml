// Read-only rendering of story blocks (headers, footers, notes, review previews and the content of
// text boxes) through the editor schema, and the drawing of shapes, which both the editing surface's
// node view and these previews use: a story preview runs no node views.
import { DOMSerializer, type Node as ProseMirrorNode } from 'prosemirror-model';
import { shapePaint } from 'ooxml-core/docx/layout';
import {
	renderWordArtSvg,
	wordArtCssShadow,
	WARP_PATH_GENERATORS,
	WORD_ART_SIZE_PT,
} from 'ooxml-core/drawingml';
import {
	EMU_PER_PIXEL,
	type Block,
	type DocumentModel,
	type ReviewDisplayMode,
	type TextBoxContent,
	type ThemeCatalog,
} from 'ooxml-core/docx';
import { paragraphAttrs, shapeOf, textBoxOf } from 'ooxml-core/docx/ui';
import { renderDomSpec } from './render-dom-spec';
import { schema } from './schema';
import { runToInlineNodes } from './run-adapter';
import { stylePreviewRuns } from './preview-run-styles';
import { linkedPictureOf } from './linked-picture';
import { paintPicture, type PictureSource } from './picture-paint';
import { placePicture, resolvePictureParts } from './picture-frame';
import { inkNodeView } from './ink-view';
import { bendWordArt } from '../word-art-envelope';

/** How story blocks are rendered. */
export interface StoryRenderOptions {
	/** Package pictures to URLs, through the editor's media cache; without it pictures show empty. */
	pictureUrl?: PictureSource;
	/**
	 * Draft view's header, footer and note previews: floating (`wp:anchor`) drawings are left out, as
	 * Word's Draft view leaves them out; inline drawings are shown.
	 */
	omitFloating?: boolean;
}

function blockNode(block: Block): ProseMirrorNode {
	if (block.type === 'paragraph') {
		const children = block.runs.flatMap((run) => runToInlineNodes(run));
		return schema.node('paragraph', paragraphAttrs(block), children);
	}
	// Filled in, as a co-author's note can have a row without cells or a cell without paragraphs.
	const filled = (name: string, content: ProseMirrorNode[], attrs?: object) =>
		schema.nodes[name]!.createAndFill(attrs, content)!;
	const rows = block.rows.map((row) =>
		filled(
			'tableRow',
			row.map((cell) => filled('tableCell', cell.paragraphs.map(blockNode))),
		),
	);
	return filled('table', rows, { id: block.id, structureEditable: false });
}

/**
 * The schema's serializer, with drawing shapes and pictures drawn as they are on the editing
 * surface (pictures from `options.pictureUrl`).
 */
function storySerializer(
	model: DocumentModel | undefined,
	options: StoryRenderOptions,
): DOMSerializer {
	const base = DOMSerializer.fromSchema(schema);
	const image = base.nodes.image!;
	const drawing = (node: ProseMirrorNode): HTMLElement => {
		const { anchored, watermark, pictureWatermark } = node.attrs;
		if (options.omitFloating && (anchored || watermark || pictureWatermark)) {
			const omitted = document.createElement('span');
			omitted.className = 'dve-floating-omitted';
			omitted.hidden = true;
			return omitted;
		}
		if (node.attrs.shape) return shapeElement(node, model, options.pictureUrl);
		if (node.attrs.ink || node.attrs.legacyInk) return inkNodeView(node).dom as HTMLElement;
		const link = linkedPictureOf(node);
		const linked = link && options.pictureUrl?.linked?.(link.picture, link.frame);
		const content = linked ?? renderDomSpec(node, image(node)).dom;
		if (!linked && (content.tagName !== 'IMG' || !options.pictureUrl)) return content;
		const frame = document.createElement('span');
		placePicture(frame, node);
		frame.append(content);
		if (!linked) paintPicture(content, node, options.pictureUrl!, undefined, model?.theme);
		return frame;
	};
	return new DOMSerializer({ ...base.nodes, image: drawing }, base.marks);
}

/**
 * A Draft view preview of a header, footer or note: its blocks read-only, pictures through the
 * editor's media cache, and floating drawings and watermarks left out as Word's Draft view leaves
 * them out.
 */
export function renderStoryPreview(
	blocks: Block[],
	model: DocumentModel | undefined,
	mode: ReviewDisplayMode = 'all',
	pictureUrl?: PictureSource,
): DocumentFragment {
	return renderBlocks(blocks, model, mode, {
		omitFloating: true,
		...(pictureUrl ? { pictureUrl } : {}),
	});
}

/** Story blocks as read-only DOM, with styles resolved through `model` when it is given. */
export function renderBlocks(
	blocks: Block[],
	model?: DocumentModel,
	mode: ReviewDisplayMode = 'all',
	options: StoryRenderOptions = {},
): DocumentFragment {
	const serializer = storySerializer(model, options);
	const fragment = document.createDocumentFragment();
	for (const block of blocks) {
		const element = serializer.serializeNode(blockNode(block)) as HTMLElement;
		element.dataset.reviewDisplay = mode;
		if (model) stylePreviewRuns(element, block, model, serializer, mode);
		fragment.append(element);
	}
	return fragment;
}

/** `wps:bodyPr` insets default to 0.1 inch left and right, 0.05 inch top and bottom. */
const DEFAULT_INSETS_EMU = {
	insetLeftEmu: 91440,
	insetTopEmu: 45720,
	insetRightEmu: 91440,
	insetBottomEmu: 45720,
};

/**
 * A text box's paragraphs laid over its shape: inset as its `wps:bodyPr` says, anchored to the top,
 * middle or bottom, turned for vertical text, unwrapped for `wrap="none"`, and clipped to the
 * shape's extent. `color` is the text colour where runs set none (`shapePaint`'s `textColor`: white
 * on the default and dark fills). The editing surface and Draft view's previews flow these
 * paragraphs by CSS; Print Layout draws the lines the page engine lays out (`TextBoxLayout`), with
 * autofit and linked boxes.
 */
export function paintWordArtEffects(element: HTMLElement, content: TextBoxContent): void {
	const style = content.wordArt;
	if (!style) return;
	if (style.outline && /^[0-9a-f]{6}$/i.test(style.outline)) {
		element.style.webkitTextStroke = `1px #${style.outline}`;
		element.style.paintOrder = 'stroke fill';
	}
	element.style.textShadow = wordArtCssShadow(style) ?? '';
}

let warpSequence = 0;

const insetPx = (content: TextBoxContent, side: keyof typeof DEFAULT_INSETS_EMU) =>
	(content[side] ?? DEFAULT_INSETS_EMU[side]) / EMU_PER_PIXEL;

export function wordArtWarpElement(
	content: TextBoxContent,
	width: number,
	height: number,
): HTMLElement | undefined {
	const style = content.wordArt;
	if (
		!style ||
		(!style.gradient && (!style.warp || !Object.hasOwn(WARP_PATH_GENERATORS, style.warp.preset)))
	)
		return undefined;
	const paragraphs = content.blocks.flatMap((block) => (block.type === 'paragraph' ? [block] : []));
	const lines = paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join(''));
	if (!lines.some(Boolean)) return undefined;
	const element = document.createElement('div');
	element.className = 'dve-text-box-content';
	element.style.padding = '0';
	element.innerHTML = renderWordArtSvg({
		id: `dve-word-art-${++warpSequence}`,
		style,
		lines,
		width,
		height,
		fontPx: (paragraphs[0]?.runs[0]?.fontSize ?? WORD_ART_SIZE_PT) * (96 / 72),
		insets: {
			left: insetPx(content, 'insetLeftEmu'),
			top: insetPx(content, 'insetTopEmu'),
			right: insetPx(content, 'insetRightEmu'),
			bottom: insetPx(content, 'insetBottomEmu'),
		},
		wrap: content.wrap !== 'none',
	});
	void bendWordArt(element);
	return element;
}

export function textBoxContentElement(
	content: TextBoxContent,
	model?: DocumentModel,
	color?: string,
	pictureUrl?: PictureSource,
): HTMLElement {
	const element = document.createElement('div');
	element.className = 'dve-text-box-content';
	paintWordArtEffects(element, content);
	if (color && /^#[0-9a-f]{6}$/i.test(color)) element.style.color = color;
	const inset = (side: keyof typeof DEFAULT_INSETS_EMU) =>
		`${Math.round(((content[side] ?? DEFAULT_INSETS_EMU[side]) / EMU_PER_PIXEL) * 100) / 100}px`;
	const upward = content.vertical === 'vert270';
	// `vert270` is drawn as `vert` turned half a turn, so its insets are given turned too.
	element.style.padding = (
		upward
			? [
					inset('insetBottomEmu'),
					inset('insetLeftEmu'),
					inset('insetTopEmu'),
					inset('insetRightEmu'),
				]
			: [
					inset('insetTopEmu'),
					inset('insetRightEmu'),
					inset('insetBottomEmu'),
					inset('insetLeftEmu'),
				]
	).join(' ');
	if (content.vertical && content.vertical !== 'horz')
		element.classList.add(upward ? 'dve-text-box-upward' : 'dve-text-box-vertical');
	if (content.wrap === 'none') element.classList.add('dve-text-box-nowrap');
	element.style.justifyContent =
		content.anchor === 'ctr' ? 'center' : content.anchor === 'b' ? 'flex-end' : 'flex-start';
	element.append(renderBlocks(content.blocks, model, 'all', pictureUrl ? { pictureUrl } : {}));
	// The box's paragraphs are not the story's: nothing may resolve them as editable blocks.
	for (const block of element.querySelectorAll('[data-id]')) block.removeAttribute('data-id');
	return element;
}

/**
 * Draws a shape node into its frame (`dom`) and drawing holder: wrapping classes, offsets, size, the
 * geometry as SVG and, for a text box, its paragraphs over it.
 */
let shapeSequence = 0;

export function paintShape(
	dom: HTMLElement,
	holder: HTMLElement,
	node: ProseMirrorNode,
	theme: ThemeCatalog | undefined,
	model: DocumentModel | undefined,
	selected = false,
	pictureUrl?: PictureSource,
): void {
	const spec = shapeOf(node.attrs.shape);
	const content = textBoxOf(node.attrs.textBoxContent);
	const width = Number(node.attrs.widthPx);
	const height = Number(node.attrs.heightPx);
	// A floating shape or text box sits where its anchor puts it, as a floating picture does.
	placePicture(dom, node, ['dve-shape', selected ? 'dve-shape-selected' : '']);
	// In front of or behind the text: the classes the arrange commands and styles know it by.
	if (dom.classList.contains('dve-float-absolute')) {
		dom.classList.add('dve-shape-floating');
		dom.classList.toggle('dve-shape-behind', dom.classList.contains('dve-float-behind'));
	}
	dom.dataset.shapePreset = spec?.preset ?? '';
	dom.style.width = `${width}px`;
	dom.style.height = `${height}px`;
	const paint = spec
		? shapePaint(
				{
					shape: spec,
					widthPx: width,
					heightPx: height,
					...(content ? { textBoxContent: content } : {}),
				},
				theme,
				undefined,
				`dve-shape-${++shapeSequence}`,
			)
		: {};
	const svg = paint.chart?.svg;
	holder.replaceChildren();
	if (svg) {
		const parsed = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
		if (parsed.localName === 'svg') {
			resolvePictureParts(parsed, pictureUrl);
			holder.append(document.importNode(parsed, true));
		}
	} else holder.textContent = String(node.attrs.unsupported ?? 'Shape');
	if (svg && paint.textBox)
		holder.append(
			wordArtWarpElement(paint.textBox, width, height) ??
				textBoxContentElement(paint.textBox, model, paint.chart?.textColor, pictureUrl),
		);
}

/** A read-only shape for a story preview, drawn as the editing surface draws it. */
function shapeElement(
	node: ProseMirrorNode,
	model: DocumentModel | undefined,
	pictureUrl: PictureSource | undefined,
): HTMLElement {
	const dom = document.createElement('span');
	const holder = document.createElement('span');
	holder.className = 'dve-shape-drawing';
	dom.append(holder);
	dom.contentEditable = 'false';
	paintShape(dom, holder, node, model?.theme, model, false, pictureUrl);
	return dom;
}
