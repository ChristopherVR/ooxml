/**
 * Charts, drawing shapes and text boxes for the Word PDF export. Their SVG (from the shared chart
 * and shape painters, the drawing Print Layout shows) goes through the shared SVG to PDF converter,
 * so they stay vector paths with real text; a text box's lines are written as the page engine laid
 * them out, clipped to its text rectangle and turned for vertical text, as `print-text-box.ts`
 * draws them. The SVG is read with the host's `DOMParser` where there is one and with the DOM-free
 * XML parser otherwise, so Node and workers write charts and shapes the same way. WordArt that
 * Print Layout warps is drawn by `pdf-word-art.ts`; its outline and shadow on laid-out lines by
 * `pdf-text-effects.ts`.
 */
import type { LayoutBlockBox } from '../layout/index';
import { pxToTwips, twipsToPx } from '../layout/units';
import { wrapsText } from '../layout/wrap';
import {
	wordArtGlowGeometry,
	wordArtReflectionGeometry,
	wordArtRgb,
	wordArtShadowGeometry,
} from '../../drawingml/index';
import {
	convertMetafilePicture,
	stripEmfPngPadding,
	type MetafileSvgImage,
	type MetafileSvgImages,
} from '../../drawingml/metafile-picture';
import { collectSvgImages, drawSvgSubtree } from '../../pdf/write/pdf-svg';
import type { PdfFontFile } from '../../pdf/write/pdf-embedded-font';
import { descendantElements, parseSvgMarkup } from '../../pdf/write/pdf-svg-dom';
import { PDF_SVG_NOTES } from '../../pdf/write/pdf-svg-notes';
import { PdfFallback } from '../../pdf/write/pdf-svg-style';
import { viewBoxMatrix } from '../../pdf/write/pdf-svg-viewbox';
import { PdfVectorPage, type PdfImageResource } from '../../pdf/write/pdf-vector';
import { signedTwipsFromPixels, twipsToPixels } from '../../units/index';
import { paintBlock } from './pdf-blocks';
import {
	paintShapeRectangles,
	readShapeRectangles,
	type ShapeRectangle,
} from './pdf-shape-rectangles';
import { paintRunEffects, paintsRunEffects } from './pdf-run-effects';
import type { WordArtDocument } from '../ui/office-word-art';
import type { DocxPdfHooks } from './pdf-hooks';
import type { DecodedPicture, DocxPdfPicture, DocxPdfPictures } from './pdf-pictures';
import type { DocxPdfReportBuilder } from './pdf-report';
import type { DocxPdfText } from './pdf-text';
import { paintPageGroup, paintPageShape } from './pdf-page-shape';
import {
	DocxPdfOutlineText,
	paintTextGlow,
	paintTextReflection,
	paintTextShadow,
} from './pdf-text-effects';
import { wordPdfPx } from './pdf-units';
import { docxPartOfHref } from '../group-picture-svg';

interface PreparedSvg {
	svg: Element;
	images: Map<string, PdfImageResource>;
	rectangles?: ShapeRectangle[];
}

type DrawingSource = 'svg' | 'emf';

const STRAIGHT_WARP_NOTE =
	'Text box warps that follow a single path (the arch, circle and button kinds) and the ring warps are drawn as straight lines.';

const REFLECTION_NOTE = 'Reflections of text were left out.';

const DATA_URL = /^data:([\w.+-]+\/[\w.+-]+)?((?:;[\w-]+=[^;,]*)*)(;base64)?,(.*)$/s;
/** Word writes the RGB channels of vector drawings to three decimal places. */
const WORD_DRAWING_COLOR = {
	mapColorChannel: (value: number) => Math.round(value * 1000) / 1000,
};
/** Word writes shape opacity from an 8-bit value. */
const WORD_SHAPE_PAINT = {
	...WORD_DRAWING_COLOR,
	mapOpacity: (value: number) => Math.round(value * 255) / 255,
};
// Word rasterizes locked canvases at integer RGB. Preserve those channels in the vector fallback.
const WORD_CANVAS_PAINT = {
	...WORD_SHAPE_PAINT,
	mapColorChannel: (value: number) => Math.ceil(value * 1e6) / 1e6,
};
/** The first family of a CSS font stack, unquoted: the name supplied fonts are matched by. */
function firstFamily(stack: string): string {
	return (stack.split(',')[0] ?? '').trim().replace(/^(['"])(.*)\1$/, '$2');
}

/** Text in a box's own colour where its runs set none (a shape's `textColor`). */
export function withTextColor(blocks: readonly LayoutBlockBox[], color: string | undefined) {
	if (!color) return blocks;
	const paint = (block: LayoutBlockBox): LayoutBlockBox =>
		block.kind === 'paragraph'
			? {
					...block,
					lines: block.lines.map((line) => ({
						...line,
						fragments: line.fragments.map((fragment) =>
							fragment.color ? fragment : { ...fragment, color },
						),
					})),
				}
			: {
					...block,
					rows: block.rows.map((row) => ({
						...row,
						cells: row.cells.map((cell) => cell.map((p) => paint(p) as typeof p)),
					})),
				};
	return blocks.map(paint);
}

export class DocxPdfDrawings {
	/** Parsed SVG by its markup, or why it cannot be written as vectors. */
	readonly #svgs = new Map<string, PreparedSvg | string>();
	readonly #metafiles = new Map<string, PreparedSvg>();
	/** The WordArt painter, loaded by `prepare` for the first shape whose text box has WordArt. */
	#wordArt: typeof import('./pdf-word-art') | undefined;
	/** Set by `exportDocxPdf` so text boxes tag lists and make links clickable. */
	hooks: DocxPdfHooks | undefined;
	/** Whose colours and styles WordArt made in Word uses. */
	document: WordArtDocument = {};
	constructor(
		readonly pictures: DocxPdfPictures,
		readonly text: DocxPdfText,
		readonly report: DocxPdfReportBuilder,
		readonly fontFiles: readonly PdfFontFile[],
	) {
		text.effects = { paintRunEffects, paintsRunEffects };
	}

	/** Parses the object's SVG and loads its pictures, so painting stays synchronous. */
	async prepare(object: DocxPdfPicture): Promise<void> {
		const markup = object.chart?.svg;
		if (markup && !this.#svgs.has(markup)) this.#svgs.set(markup, await this.#parse(markup));
		// The same chunk also turns a text box by its shape's rotation (`turnTextBox`).
		if (
			(markup &&
				object.chart?.shape &&
				(object.textBox?.wordArt || object.textBox?.textWarp || object.chart.rotation)) ||
			object.groupTextBoxes?.some(
				(child) => child.textBox.wordArt || child.textBox.textWarp || child.rotation,
			)
		)
			this.#wordArt ??= await import('./pdf-word-art');
	}

	/** Prepares a bounded EMF or WMF replay using the shared graphics converter. */
	async prepareMetafile(
		partName: string,
		bytes: Uint8Array,
		drawn: { width: number; height: number },
	): Promise<'vector' | DecodedPicture | undefined> {
		const result = await convertMetafilePicture(bytes, {
			...drawn,
			fonts: this.fontFiles.map(({ data }) => data),
			idPrefix: 'docx-emf-',
			vector: async (markup, { pathClips, images }) => {
				if (pathClips) return undefined;
				const prepared = await this.#parse(markup, 'emf', images);
				return typeof prepared === 'string' ? undefined : prepared;
			},
		});
		if (!result) return undefined;
		if ('raster' in result) return result.raster;
		this.#metafiles.set(partName, result.vector);
		return 'vector';
	}

	hasMetafile(partName: string): boolean {
		return this.#metafiles.has(partName);
	}

	drawMetafile(page: PdfVectorPage, partName: string, width: number, height: number): boolean {
		const prepared = this.#metafiles.get(partName);
		if (!prepared) return false;
		const { svg, images } = prepared;
		page.save();
		page.concat(viewBoxMatrix(svg, width, height));
		for (const code of drawSvgSubtree(page, svg, images, this.text.fonts))
			this.report.note(PDF_SVG_NOTES[code]);
		page.restore();
		return true;
	}

	async #parse(
		markup: string,
		source: DrawingSource = 'svg',
		embedded?: MetafileSvgImages,
	): Promise<PreparedSvg | string> {
		const svg = await parseSvgMarkup(markup);
		if (!svg) return 'The drawing could not be read.';
		for (const node of [svg, ...descendantElements(svg)])
			if (node.hasAttribute('font-family'))
				node.setAttribute('font-family', firstFamily(node.getAttribute('font-family')!));
		const images = new Map<string, PdfImageResource>();
		for (const href of collectSvgImages(svg)) {
			const image = await this.#dataImage(href, source, embedded?.get(href));
			if (image) images.set(href, image);
		}
		try {
			// Complex metafile clips can depend on raster operations the vector replay approximates.
			// Reject them before any of the drawing reaches a page.
			drawSvgSubtree(new PdfVectorPage(10, 10), svg, images, this.text.fonts, 1, source !== 'emf');
		} catch (error) {
			if (error instanceof PdfFallback)
				return `The drawing has content the PDF export cannot write as vectors (${error.message}).`;
			throw error;
		}
		const rectangles =
			source === 'svg' &&
			(markup.includes('data-word-rectangle=') ||
				(svg.getAttribute('aria-label') === 'Group' && markup.includes('<rect ')))
				? readShapeRectangles(svg)
				: undefined;
		return { svg, images, ...(rectangles && { rectangles }) };
	}

	/** A picture embedded in the SVG as a data URL; nothing else is ever fetched. */
	async #dataImage(
		href: string,
		source: DrawingSource,
		embedded?: MetafileSvgImage,
	): Promise<PdfImageResource | undefined> {
		const part = docxPartOfHref(href);
		if (part) return this.pictures.partResource(part);
		if (embedded) return (await this.pictures.decode(embedded.bytes, embedded.mime)) ?? undefined;
		const match = DATA_URL.exec(href);
		const base64 = match?.[3] ? match[4] : undefined;
		if (!base64 || typeof atob === 'undefined') return undefined;
		try {
			const binary = atob(base64.trim());
			const bytes = new Uint8Array(binary.length);
			for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index);
			const mime = match?.[1] ?? '';
			const picture = source === 'emf' ? stripEmfPngPadding(bytes, mime) : bytes;
			return (await this.pictures.decode(picture, mime)) ?? undefined;
		} catch {
			return undefined;
		}
	}

	/** Draws a chart or shape (and its text box) into its box at (x, y). */
	draw(page: PdfVectorPage, object: DocxPdfPicture, x: number, y: number, pageFloat = false): void {
		const chart = object.chart;
		if (!chart) return;
		// Word draws inline shapes one twip toward the floating table's top-left.
		if (object.inFloatingTable) {
			x -= 1 / 15;
			y -= 1 / 15;
		}
		if (chart.pageShape?.legacyVml) {
			x = twipsToPx(pxToTwips(x));
			y = twipsToPx(pxToTwips(y));
		}
		const topEffect = object.inFloatingTable ? (object.inlineEffectExtentPx?.top ?? 0) : 0;
		const textY = y + wordPdfPx(topEffect) - topEffect;
		const kind = chart.equation ? 'equation' : chart.shape ? 'shape' : 'chart';
		const prepared = chart.svg ? this.#svgs.get(chart.svg) : undefined;
		if (!chart.svg)
			this.report.omitted(kind, `${chart.label} has no drawing to export (only its frame).`);
		else if (!prepared || typeof prepared === 'string')
			this.report.omitted(kind, prepared ?? 'The drawing was not prepared for the export.');
		else if (chart.pageShape && (pageFloat || (object.textBox && !this.text.origin)))
			paintPageShape(page, this.text.pageHeightPx, object, chart.pageShape, x, y, !pageFloat);
		else {
			const paintedGroup =
				(pageFloat || !this.text.origin) &&
				chart.groupShape &&
				!chart.lockedCanvas &&
				paintPageGroup(page, this.text.pageHeightPx, prepared.svg, x, y);
			if (!paintedGroup) this.#paintSvg(page, prepared, object, x, y, !!chart.shape);
		}
		// Print Layout draws warped and gradient WordArt in place of the laid-out lines.
		const box = object.textBox;
		const wordArt = this.#wordArt;
		const styledEnvelope = this.#usesStyledEnvelope(object);
		if (chart.svg && chart.shape && box && wordArt?.isDrawnAsWordArt(box) && !styledEnvelope)
			wordArt.paintWordArt(
				page,
				this.text,
				this.report,
				box,
				x,
				y,
				object.widthPx,
				object.heightPx,
			);
		else if (object.textBoxLayout) {
			const pageAligned =
				!wrapsText(object) &&
				!!prepared &&
				typeof prepared !== 'string' &&
				prepared.rectangles?.length === 1;
			this.#paintTextBox(page, object, x, textY, pageAligned, styledEnvelope);
		} else if (object.textBox)
			this.report.omitted('textBox', 'A text box the page engine did not lay out was left out.');
		if (object.groupTextBoxes?.length) {
			// Layout has already composed the ancestor turns into each frame.
			for (const child of object.groupTextBoxes) {
				const childObj: DocxPdfPicture = {
					partName: '',
					contentType: '',
					widthPx: child.widthPx,
					heightPx: child.heightPx,
					chart: {
						label: 'Shape',
						shape: true,
						textColor: child.textColor,
						...(child.rotation ? { rotation: child.rotation } : {}),
					},
					textBox: child.textBox,
					textBoxLayout: child.layout,
				};
				const childEnvelope = this.#usesStyledEnvelope(childObj);
				if (wordArt?.isDrawnAsWordArt(child.textBox) && !childEnvelope) {
					page.save();
					wordArt.turnTextBox(page, childObj, x + child.xPx, y + child.yPx, (px, py) => [px, py]);
					wordArt.paintWordArt(
						page,
						this.text,
						this.report,
						child.textBox,
						x + child.xPx,
						y + child.yPx,
						child.widthPx,
						child.heightPx,
					);
					page.restore();
				} else {
					this.#paintTextBox(
						page,
						childObj,
						x + child.xPx,
						y + child.yPx,
						!child.rotation,
						childEnvelope,
					);
				}
			}
		}
	}

	#paintSvg(
		page: PdfVectorPage,
		{ svg, images, rectangles }: PreparedSvg,
		object: DocxPdfPicture,
		x: number,
		y: number,
		shape: boolean,
	): void {
		const paint = object.chart?.lockedCanvas
			? WORD_CANVAS_PAINT
			: shape
				? WORD_SHAPE_PAINT
				: WORD_DRAWING_COLOR;
		if (
			shape &&
			rectangles &&
			!object.chart?.lockedCanvas &&
			!this.text.origin &&
			this.text.pageHeightPx > 0
		) {
			paintShapeRectangles(page, rectangles, this.text.pageHeightPx, x, y, paint);
			return;
		}
		// A shape is drawn at its SVG's own size and its outline may pass its box; a chart is
		// stretched to its box and clipped to it, as Print Layout shows them.
		const size = (name: 'width' | 'height', fallback: number) =>
			shape ? Number(svg.getAttribute(name)) || fallback : fallback;
		page.save();
		if (!shape) {
			page.rect(x, y, object.widthPx, object.heightPx);
			page.op('W n');
		} else {
			// Word places shape paths on the twip grid measured from the PDF page box.
			const height = this.text.pageHeightPx;
			x = twipsToPixels(signedTwipsFromPixels(x));
			y = twipsToPixels(signedTwipsFromPixels(y)) - (wordPdfPx(height) - height);
			if (object.chart?.lockedCanvas) {
				page.rect(x, y, object.widthPx, object.heightPx);
				page.op('W n');
			}
		}
		page.concat([1, 0, 0, 1, x, y]);
		page.concat(viewBoxMatrix(svg, size('width', object.widthPx), size('height', object.heightPx)));
		const draw = () => {
			for (const code of drawSvgSubtree(page, svg, images, this.text.fonts, 1, true, paint))
				this.report.note(PDF_SVG_NOTES[code]);
		};
		// Word writes DrawingML shape colours to three significant digits in DeviceRGB.
		if (shape && !object.chart?.lockedCanvas) page.withRgbPrecision(3, draw);
		else draw();
		page.restore();
	}

	#usesStyledEnvelope(object: DocxPdfPicture): boolean {
		const box = object.textBox;
		const layout = object.textBoxLayout;
		return Boolean(
			box?.textWarp &&
			box.wordArt &&
			layout &&
			layout.frame.widthPx > 0 &&
			layout.frame.heightPx > 0 &&
			!layout.rotation &&
			this.#wordArt?.canPaintStyledEnvelope(box.textWarp, box.wordArt),
		);
	}

	#paintTextBox(
		page: PdfVectorPage,
		object: DocxPdfPicture,
		x: number,
		y: number,
		pageAligned = false,
		styledEnvelope = false,
	): void {
		const layout = object.textBoxLayout!;
		const { frame, rotation } = layout;
		const length = rotation ? frame.heightPx : frame.widthPx;
		const depth = rotation ? frame.widthPx : frame.heightPx;
		const legacyVml = object.chart?.pageShape?.legacyVml;
		const ox = x + (legacyVml ? twipsToPx(pxToTwips(frame.xPx)) : frame.xPx);
		const oy = y + (legacyVml ? twipsToPx(pxToTwips(frame.yPx)) : frame.yPx);
		const previousOrigin = this.text.origin;
		const style = object.textBox?.wordArt;
		const textWarp = rotation ? undefined : object.textBox?.textWarp;
		const office = textWarp && this.#wordArt?.officeWordArtLook(object.textBox, this.document);
		if (office?.style.reflection) this.report.note(REFLECTION_NOTE);
		// Horizontal text on the page uses its device grid even when a group scales the box.
		const pageSpace =
			pageAligned && !rotation && !object.chart?.rotation && !previousOrigin && !style && !textWarp;
		const mapPoint = (lx: number, ly: number): [number, number] => {
			if (rotation === 90) return [ox + depth - ly, oy + lx];
			if (rotation === 270) return [ox + ly, oy + length - lx];
			return [ox + lx, oy + ly];
		};
		const hooks = this.hooks;
		hooks?.close();
		page.save();
		// The shape's own rotation turns the box and its text about the shape's centre (#441).
		const turned = this.#wordArt?.turnTextBox(page, object, x, y, mapPoint);
		page.rect(ox, oy, frame.widthPx, frame.heightPx);
		page.op('W n');
		if (!pageSpace) page.concat([1, 0, 0, 1, ox, oy]);
		// Turned about the frame's top-left: `vert` puts the first line at the right, `vert270` left.
		if (rotation === 90) page.concat([0, 1, -1, 0, depth, 0]);
		if (rotation === 270) page.concat([0, -1, 1, 0, 0, length]);
		const blocks = withTextColor(layout.blocks, object.chart?.textColor);
		// Word's leader grid is the page's, also in a text box and along turned text (#441).
		this.text.origin = pageSpace ? [undefined, 0, 0, length] : [rotation, ox, oy, length];
		const { plain } = this.text;
		// What the box or the warp paints of the letters' look is not painted with each run again.
		this.text.plain ||= !!style || !!textWarp;
		if (!styledEnvelope) {
			// WordArt outline, glow, reflection and shadow on the lines, as `paintWordArtEffects` paints them.
			const reflection = style && wordArtReflectionGeometry(style);
			if (reflection) paintTextReflection(page, this.text, this.pictures, blocks, reflection);
			const glow = style && wordArtGlowGeometry(style);
			if (glow) paintTextGlow(page, this.text, this.pictures, blocks, glow);
			const shadow = style && wordArtShadowGeometry(style);
			if (shadow) paintTextShadow(page, this.text, this.pictures, blocks, shadow);
		}
		// A `prstTxWarp`: the lines bent as one block, with the text written invisibly over them.
		const wordArt = this.#wordArt;
		let warped = false;
		if (textWarp && wordArt) {
			hooks?.decoration();
			warped = wordArt.paintWarpedText(
				page,
				this.text,
				this.pictures,
				blocks,
				textWarp,
				frame.widthPx,
				frame.heightPx,
				styledEnvelope ? style : office?.style,
				office?.outlinePx,
			);
			hooks?.close();
			if (!warped) this.report.note(STRAIGHT_WARP_NOTE);
			this.text.plain = plain || !!style;
		}
		// `-webkit-text-stroke: 1px`.
		const outline = wordArtRgb(style?.outline);
		const text =
			warped && wordArt
				? new wordArt.DocxPdfInvisibleText(this.text)
				: outline
					? new DocxPdfOutlineText(this.text, { color: outline, width: 1 })
					: this.text;
		const painter = { page, text, pictures: this.pictures, ...(hooks ? { hooks } : {}) };
		const paint = () => {
			for (const block of blocks)
				paintBlock(painter, block, pageSpace ? ox : 0, pageSpace ? oy : 0);
		};
		if (hooks && pageSpace) hooks.textBox(paint);
		else if (hooks) hooks.withTransform(turned ?? mapPoint, () => hooks.textBox(paint));
		else paint();
		hooks?.close();
		this.text.origin = previousOrigin;
		this.text.plain = plain;
		page.restore();
	}
}
