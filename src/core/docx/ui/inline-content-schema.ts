import type { DOMOutputSpec, NodeSpec, MarkSpec } from 'prosemirror-model';
import { inlineRunFormattingAttrs, inlineRunPropertiesDomAttrs } from './inline-run-properties';
import { runFormatFromData } from './run-properties-data';
import { chartNodeSpec } from './chart-spec';
import { inkClipboardAttrs, inkFromClipboard } from './ink-clipboard';
import { isWordNavigableHref } from '../hyperlink';

const safeAttrValue = (value: unknown): string => String(value ?? '').replace(/[;{}"]/g, '');

/**
 * CSS class approximating a floating picture's wrapping: square/tight/through wrapping floats it
 * left or right, top-and-bottom puts it on its own line, and no wrapping (in front of/behind text)
 * keeps it in line. Offsets beyond roughly half a page width are treated as right-aligned.
 */
export function placementClass(value: unknown): string {
	if (typeof value !== 'string') return '';
	let placement: { wrap?: string; align?: string; offsetXPx?: number };
	try {
		placement = JSON.parse(value);
	} catch {
		return '';
	}
	const side =
		placement.align === 'right' || placement.align === 'outside'
			? 'right'
			: placement.align === 'center'
				? 'center'
				: placement.align
					? 'left'
					: (placement.offsetXPx ?? 0) > 312
						? 'right'
						: 'left';
	if (placement.wrap === 'topAndBottom') return `dve-float-block dve-float-block-${side}`;
	if (placement.wrap === 'square' || placement.wrap === 'tight' || placement.wrap === 'through')
		return side === 'center' ? 'dve-float-block dve-float-block-center' : `dve-float-${side}`;
	return '';
}

/** A text box's lines as read-only child spans of its placeholder. */
function textBoxLines(value: unknown): DOMOutputSpec[] {
	if (typeof value !== 'string') return [];
	try {
		const lines: unknown = JSON.parse(value);
		return Array.isArray(lines)
			? lines.map((line) => ['span', { class: 'dve-textbox-line' }, String(line)] as DOMOutputSpec)
			: [];
	} catch {
		return [];
	}
}

/**
 * Inline picture atom: a placeholder span for unsupported drawings, an `<img>` for real pictures.
 * Actual `src` resolution from package media bytes happens in a node view (image-media.ts), not here.
 *
 * Its attributes are described here, where a published bundle leaves the text out:
 *
 * - `sourcePartName`: the part a picture was read with, once its image was changed.
 * - `decorative`: marked decorative in the file: assistive technology skips it.
 * - `hidden`: marked as not shown in the file (`wp:docPr/@hidden`).
 * - `placement`: floating picture wrapping/position (`PicturePlacement`) as JSON; display
 *   only.
 * - `svgPartName`: SVG original shown instead of the PNG fallback in `partName`.
 * - `effects`: the picture's effect list, border and outline shape (`pic:spPr`) as JSON;
 *   drawn in its frame.
 * - `textBoxText`: A text box's paragraphs as a JSON string array; shown read-only inside its
 *   placeholder.
 * - `textBoxEditable`: the text box is the simple editable form; `textBoxBorder` is its
 *   outline.
 * - `textBoxContent`: A shape's or text box's content (`TextBoxContent`) as JSON; drawn
 *   read-only over its shape.
 * - `diagram`: A SmartArt graphic (`DocxDiagram`) as JSON; shown read-only by the SmartArt
 *   node view.
 * - `chart`: A chart (`DocxChart`) as JSON; painted read-only from its cached values
 *   (`chart-spec.ts`).
 * - `payload`: the native GLB or embedded Office package paired with this preview.
 * - `shape`: A drawing shape (`ShapeSpec`) as JSON; drawn as SVG by the shape node view.
 * - `ink`: ink (`DocxInk`) as JSON; drawn as SVG and edited on the Draw tab.
 * - `legacyInk`: legacy VML ink (`LegacyVmlInk`) as JSON; drawn read only, never edited.
 * - `watermark`: A header watermark (`WatermarkSpec` or `PictureWatermarkSpec`) as JSON, kept
 *   through edits.
 * - `signatureLine`: A signature line (`SignatureLineSpec`) as JSON, kept through edits.
 * - `webVideo`: An online video (`WebVideoSpec`) as JSON, kept through edits.
 * - `linkedPicture`: A picture linked at a web address (`LinkedPicture`) as JSON, kept
 *   through edits.
 */
export const imageNodeSpec: NodeSpec = {
	group: 'inline',
	inline: true,
	atom: true,
	selectable: true,
	attrs: {
		...inlineRunFormattingAttrs,
		format: { default: null },
		relId: { default: '' },
		partName: { default: '' },
		contentType: { default: '' },
		sourcePartName: { default: null },
		widthPx: { default: 96 },
		heightPx: { default: 96 },
		altText: { default: null },
		title: { default: null },
		drawingId: { default: null },
		drawingName: { default: null },
		decorative: { default: null },
		hidden: { default: null },
		anchored: { default: false },
		placement: { default: null },
		inlineEffectExtentPx: { default: null },
		svgPartName: { default: null },
		pictureFill: { default: null },
		effects: { default: null },
		frameFill: { default: null },
		outline: { default: null },
		geometry: { default: null },
		picture3d: { default: null },
		vmlFloat: { default: false },
		vmlPicture: { default: false },
		transform: { default: null },
		unsupported: { default: null },
		textBoxText: { default: null },
		textBoxEditable: { default: null },
		textBoxBorder: { default: null },
		textBoxContent: { default: null },
		diagram: { default: null },
		chart: { default: null },
		payload: { default: null },
		shape: { default: null },
		ink: { default: null },
		legacyInk: { default: null },
		watermark: { default: null },
		pictureWatermark: { default: null },
		signatureLine: { default: null },
		webVideo: { default: null },
		linkedPicture: { default: null },
	},
	parseDOM: [
		{
			tag: 'img[data-docx-image], span[data-docx-image-placeholder]',
			getAttrs: (el) => ({
				format: runFormatFromData((el as HTMLElement).dataset.runProperties),
				relId: (el as HTMLElement).dataset.relId || '',
				partName: (el as HTMLElement).dataset.partName || '',
				contentType: (el as HTMLElement).dataset.contentType || '',
				sourcePartName: (el as HTMLElement).dataset.sourcePart || null,
				widthPx: Number((el as HTMLElement).dataset.widthPx) || 96,
				heightPx: Number((el as HTMLElement).dataset.heightPx) || 96,
				altText: (el as HTMLElement).getAttribute('alt') || null,
				title: (el as HTMLElement).getAttribute('title') || null,
				decorative: (el as HTMLElement).dataset.decorative === '1' || null,
				anchored: (el as HTMLElement).dataset.anchored === '1',
				unsupported: (el as HTMLElement).dataset.unsupported || null,
				...inkFromClipboard(el as HTMLElement),
			}),
		},
	],
	toDOM: (node) =>
		node.attrs.chart
			? chartNodeSpec(node)
			: node.attrs.unsupported
				? [
						'span',
						{
							'data-docx-image-placeholder': '1',
							...inlineRunPropertiesDomAttrs(node),
							...(node.attrs.diagram ? { 'data-docx-smartart': '1' } : {}),
							...inkClipboardAttrs(node),
							class: 'dve-image-placeholder',
							style: `width:${cssPixels(node.attrs.widthPx)}px;height:${cssPixels(node.attrs.heightPx)}px`,
						},
						String(node.attrs.unsupported),
						...textBoxLines(node.attrs.textBoxText),
					]
				: [
						'img',
						{
							'data-docx-image': '1',
							...inlineRunPropertiesDomAttrs(node),
							'data-rel-id': node.attrs.relId,
							'data-part-name': node.attrs.partName,
							'data-content-type': node.attrs.contentType,
							...(node.attrs.sourcePartName
								? { 'data-source-part': node.attrs.sourcePartName }
								: {}),
							'data-width-px': String(node.attrs.widthPx),
							'data-height-px': String(node.attrs.heightPx),
							'data-anchored': node.attrs.anchored ? '1' : '0',
							class: [
								'dve-image',
								node.attrs.anchored ? 'dve-image-anchored' : '',
								placementClass(node.attrs.placement),
							]
								.filter(Boolean)
								.join(' '),
							alt: node.attrs.altText || '',
							// A decorative picture is skipped, whatever description it kept.
							...(node.attrs.decorative ? { role: 'presentation', 'data-decorative': '1' } : {}),
							title: node.attrs.title || '',
							width: String(node.attrs.widthPx),
							height: String(node.attrs.heightPx),
						},
					],
};

/**
 * A size attribute as a number of CSS pixels. Node attributes can come from a collaboration peer,
 * so anything that is not a finite number becomes 0 instead of reaching the style text.
 */
function cssPixels(value: unknown): number {
	const pixels = Number(value);
	return Number.isFinite(pixels) ? pixels : 0;
}

/** Only these schemes are ever placed in a rendered `href`; other targets stay in the model only. */
export function isNavigableHref(href: unknown): href is string {
	return isWordNavigableHref(href);
}

/** `w:hyperlink` (external `href` or internal `anchor`), with an optional tooltip. */
export const linkMarkSpec: MarkSpec = {
	attrs: {
		href: { default: null },
		anchor: { default: null },
		tooltip: { default: null },
		relationshipId: { default: null },
	},
	inclusive: false,
	parseDOM: [
		{
			tag: 'a[data-docx-link]',
			getAttrs: (el) => ({
				href:
					(el as HTMLElement).dataset.href ||
					((el as HTMLElement).dataset.anchor ? null : (el as HTMLElement).getAttribute('href')) ||
					null,
				anchor: (el as HTMLElement).dataset.anchor || null,
				tooltip: (el as HTMLElement).getAttribute('title') || null,
			}),
		},
	],
	toDOM: (mark) => [
		'a',
		{
			'data-docx-link': '1',
			href: isNavigableHref(mark.attrs.href)
				? mark.attrs.href
				: mark.attrs.anchor
					? `#${safeAttrValue(mark.attrs.anchor)}`
					: '',
			...(mark.attrs.href ? { 'data-href': mark.attrs.href } : {}),
			...(mark.attrs.anchor ? { 'data-anchor': mark.attrs.anchor } : {}),
			...(mark.attrs.tooltip ? { title: mark.attrs.tooltip } : {}),
			class: 'dve-link',
		},
		0,
	],
};
