import { parseCssDeclarations } from '../text/css-values';
import { EMU_PER_PIXEL } from '../units/constants';
import { elements, first, NS } from '../xml/index';
import type { DrawingContext } from './drawing';
import type { InlineImage, TextBoxContent } from './inline-model';
import type { GroupPicture, GroupShapeChild, ShapeSpec } from './shape-model';
import type { VmlTypeLookup } from '../drawingml/vml-types';
import {
	isVmlShape,
	vmlFloat,
	vmlImageData,
	vmlImageId,
	vmlLengthPx,
	vmlPictureFill,
	VML_NS,
} from './vml-placement';
import { vmlShapeSpec, vmlShapeTypes, vmlTransform } from './vml-shape';
import { vmlLineGeometry } from './vml-line';
import { vmlAlignmentBounds } from './vml-alignment-bounds';
import { vmlPictureTile } from './vml-tile';
import type { XmlElement } from './xml';

function textBoxInsets(box: XmlElement): Partial<TextBoxContent> {
	const inset = box.getAttribute('inset')?.split(',');
	if (!inset?.length || inset.length !== 4) return {};
	const [left, top, right, bottom] = inset.map((value) =>
		Math.max(0, Math.round(vmlLengthPx(value) * EMU_PER_PIXEL)),
	);
	return {
		insetLeftEmu: left!,
		insetTopEmu: top!,
		insetRightEmu: right!,
		insetBottomEmu: bottom!,
	};
}

function storyLayout(shape: XmlElement, box: XmlElement): Partial<TextBoxContent> {
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	const textboxStyle = parseCssDeclarations(box.getAttribute('style') ?? '');
	const flow = textboxStyle.get('layout-flow')?.toLowerCase();
	const vertical = flow === 'vertical' || flow === 'vertical-ideographic' ? 'vert' : undefined;
	const value = (style.get('v-text-anchor') ?? textboxStyle.get('v-text-anchor'))?.toLowerCase();
	const anchor = value === 'middle' ? 'ctr' : value === 'bottom' ? 'b' : undefined;
	return {
		...textBoxInsets(box),
		...(vertical ? { vertical } : {}),
		...(anchor ? { anchor } : {}),
		...(style.get('mso-wrap-style')?.toLowerCase() === 'none' ? { wrap: 'none' as const } : {}),
	};
}

const textFrameOnly: ShapeSpec = {
	preset: 'rect',
	legacyVml: true,
	fill: { kind: 'none' },
	line: { fill: { kind: 'none' } },
};

type PictureResolver = (id: string) => GroupPicture | undefined;

const shapeGeometry = ({ preset, adjustments }: ShapeSpec) => ({
	preset,
	...(adjustments && { adjustments }),
});

/** What of a shape its fill covers, for the picture that is its fill. */
function filledOutline(shape: ShapeSpec | undefined): Pick<GroupPicture, 'geometry' | 'fillPaths'> {
	if (shape?.vmlPaths) return { fillPaths: shape.vmlPaths.filter((path) => path.fill !== 'none') };
	return shape && shape.preset !== 'rect' ? { geometry: shapeGeometry(shape) } : {};
}

/**
 * The picture of a shape: its image, or the frame fill that is stretched over its outline. A
 * tiled one keeps its own size; a patterned one is not drawn.
 */
function pictureOf(
	shape: XmlElement,
	resolve: PictureResolver,
	artwork: ShapeSpec | undefined,
	sizes: DrawingContext['pictureSizes'],
	box: { widthPx: number; heightPx: number },
): GroupPicture | undefined {
	let data = vmlImageData(shape);
	let tiled = false;
	let outline: ReturnType<typeof filledOutline> = {};
	if (!data) {
		outline = filledOutline(artwork);
		// None of its paths takes a fill.
		if (outline.fillPaths && !outline.fillPaths.length) return;
		const fill = first(shape, 'fill', VML_NS);
		const type = fill?.getAttribute('type');
		tiled = type === 'tile';
		if (
			!fill ||
			(!tiled && type !== 'frame') ||
			/^(?:f|false|0)$/i.test(shape.getAttribute('filled') ?? '') ||
			/^(?:f|false|0)$/i.test(fill.getAttribute('on') ?? '')
		)
			return;
		data = fill;
	}
	const id = vmlImageId(data);
	const picture = id && resolve(id);
	if (!picture) return;
	const tile = tiled ? vmlPictureTile(data, sizes?.get(picture.partName), box) : undefined;
	if (tiled && !tile) return;
	const pictureFill = vmlPictureFill(data);
	const altText = shape.getAttribute('alt') || data.getAttribute('title');
	return {
		...picture,
		...(pictureFill.crop || pictureFill.effects ? { pictureFill } : {}),
		...(altText && { altText }),
		...(shape.localName === 'oval' && { geometry: { preset: 'ellipse' } }),
		...outline,
		...(tile && { tile }),
	};
}

/** A preview and its outline share one transform. The text still belongs to
 * the original VML shape, including its source index for story edits. */
function pictureFrame(
	shape: ShapeSpec,
	picture: GroupPicture,
	widthPx: number,
	heightPx: number,
): ShapeSpec {
	const { rotation, flipH, flipV, ...outline } = shape;
	const frame = { xPx: 0, yPx: 0, widthPx, heightPx };
	return {
		...textFrameOnly,
		...(rotation && { rotation }),
		...(flipH && { flipH }),
		...(flipV && { flipV }),
		groupExtent: frame,
		groupChildren: [
			{ ...frame, picture },
			{ ...frame, shape: { ...outline, fill: { kind: 'none' } } },
		],
	};
}

function groupLength(value: string | undefined, scale: number, extent: number, origin = 0) {
	const token = value?.trim().toLowerCase() ?? '';
	if (token.endsWith('%')) {
		const pct = Number(token.slice(0, -1));
		return Number.isFinite(pct) ? (extent * pct) / 100 : 0;
	}
	if (/[a-z]$/.test(token)) return vmlLengthPx(token);
	return (vmlLengthPx(token) - origin) * scale;
}

function vmlGroup(
	group: XmlElement,
	context: DrawingContext,
	resolve: PictureResolver,
	parent: VmlTypeLookup<XmlElement>,
	prefix: string,
	size?: { widthPx: number; heightPx: number },
	depth = 0,
): InlineImage | undefined {
	if (depth >= 64) return;
	const lookup = vmlShapeTypes(group, parent);
	const [baseX = 0, baseY = 0] = (group.getAttribute('coordorigin') ?? '').split(',').map(Number);
	const [coordWidth, coordHeight] = (group.getAttribute('coordsize') ?? '21600,21600')
		.split(',')
		.map(Number);
	const style = parseCssDeclarations(group.getAttribute('style') ?? '');
	const widthPx = size?.widthPx ?? vmlLengthPx(style.get('width'));
	const heightPx = size?.heightPx ?? vmlLengthPx(style.get('height'));
	if (
		!coordWidth ||
		!coordHeight ||
		widthPx <= 0 ||
		heightPx <= 0 ||
		![baseX, baseY, coordWidth, coordHeight].every(Number.isFinite)
	)
		return;
	const scaleX = widthPx / coordWidth;
	const scaleY = heightPx / coordHeight;
	const children: GroupShapeChild[] = [];
	const source = elements(group);
	let hasText = false;
	for (const [sourceIndex, child] of source.entries()) {
		if (child.namespaceURI !== VML_NS) continue;
		if (child.localName === 'line') {
			const line = vmlLineGeometry(child);
			if (line)
				children.push({
					sourceIndex,
					shape: line.shape,
					xPx: (line.xPx - baseX) * scaleX,
					yPx: (line.yPx - baseY) * scaleY,
					widthPx: line.widthPx * scaleX,
					heightPx: line.heightPx * scaleY,
				});
			continue;
		}
		const pos = parseCssDeclarations(child.getAttribute('style') ?? '');
		const frame = {
			sourceIndex,
			xPx: groupLength(pos.get('left'), scaleX, widthPx, baseX),
			yPx: groupLength(pos.get('top'), scaleY, heightPx, baseY),
			widthPx: groupLength(pos.get('width'), scaleX, widthPx),
			heightPx: groupLength(pos.get('height'), scaleY, heightPx),
		};
		if (frame.widthPx <= 0 || frame.heightPx <= 0) continue;
		const childPrefix = `${prefix}${sourceIndex}-`;
		if (child.localName === 'group') {
			const inner = vmlGroup(child, context, resolve, lookup, childPrefix, frame, depth + 1);
			if (inner?.shape) children.push({ ...frame, shape: inner.shape });
			if (inner?.unsupported === 'Legacy VML text box group') hasText = true;
			continue;
		}
		if (!isVmlShape(child) && child.localName !== 'image') continue;
		const box = first(child, 'textbox', VML_NS);
		const content = box && first(box, 'txbxContent', NS.w);
		const artwork = vmlShapeSpec(child, lookup);
		const picture = pictureOf(child, resolve, artwork, context.pictureSizes, frame);
		if (!content && vmlImageData(child)) {
			if (picture)
				children.push({ ...frame, picture: { ...picture, transform: vmlTransform(child) } });
			continue;
		}
		const text =
			content &&
			Array.from(content.getElementsByTagNameNS(NS.w, 'p'), (p) =>
				Array.from(p.getElementsByTagNameNS(NS.w, 't'), (t) => t.textContent ?? '').join(''),
			);
		if (!artwork && !content && !picture) continue;
		const spec = artwork ?? { ...textFrameOnly, ...vmlTransform(child) };
		if (picture) {
			// A separate paint layer keeps this shape's paragraphs in the group's text layout.
			// Only the story below owns the XML source index.
			const { sourceIndex: _index, ...bounds } = frame;
			children.push({ ...bounds, picture: { ...picture, transform: vmlTransform(child) } });
		}
		const blocks = content && context.parseBlocks?.(content, childPrefix);
		if (blocks?.length || text?.some(Boolean)) hasText = true;
		children.push({
			...frame,
			...(blocks && box && { textBoxContent: { blocks, ...storyLayout(child, box) } }),
			shape: {
				...spec,
				...(picture && { fill: { kind: 'none' as const } }),
				...(text ? { text } : {}),
			},
		});
	}
	const floating = vmlFloat(group, group);
	const placement = floating?.placement;
	const outline =
		placement?.align || placement?.alignV
			? vmlAlignmentBounds(children, widthPx, heightPx)
			: undefined;
	return {
		relId: '',
		partName: '',
		contentType: '',
		widthPx,
		heightPx,
		...(floating?.anchored ? { anchored: true, vmlFloat: true } : {}),
		...(placement
			? {
					placement: outline
						? { ...placement, effectExtentPx: outline, alignToTwips: true }
						: placement,
				}
			: {}),
		unsupported: hasText ? 'Legacy VML text box group' : 'Legacy VML drawing group',
		...(children.length && {
			shape: {
				...textFrameOnly,
				...vmlTransform(group),
				groupChildren: children,
				groupExtent: { xPx: 0, yPx: 0, widthPx, heightPx },
			},
		}),
	};
}

/** Read VML groups and text boxes through the same shape layout as DrawingML. */
export function parseVmlTextBox(
	pict: XmlElement,
	context: DrawingContext,
	resolve: PictureResolver,
): InlineImage | undefined {
	const group = first(pict, 'group', VML_NS);
	if (group)
		return vmlGroup(
			group,
			context,
			resolve,
			vmlShapeTypes(pict),
			`vml${group.getAttribute('id') ?? 'group'}-`,
		);
	const shape = elements(pict).find(isVmlShape);
	if (!shape) return undefined;
	const box = first(shape, 'textbox', VML_NS);
	const content = box && first(box, 'txbxContent', NS.w);
	const artwork = vmlShapeSpec(shape, vmlShapeTypes(pict));
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	const floating = vmlFloat(shape);
	const widthPx = floating?.widthPx ?? vmlLengthPx(style.get('width'));
	const heightPx = floating?.heightPx ?? vmlLengthPx(style.get('height'));
	const picture = pictureOf(shape, resolve, artwork, context.pictureSizes, { widthPx, heightPx });
	if (!content && (!picture || vmlImageData(shape))) return;
	if (!(widthPx > 0 && heightPx > 0)) return undefined;
	const spec = artwork ?? { ...textFrameOnly, ...vmlTransform(shape) };
	const frame: InlineImage = {
		relId: '',
		partName: '',
		contentType: '',
		widthPx,
		heightPx,
		...(floating?.anchored ? { anchored: true, vmlFloat: true } : {}),
		...(floating?.placement ? { placement: floating.placement } : {}),
		...(!artwork && !picture ? { unsupported: 'Legacy VML text box outline' } : {}),
		shape: picture ? pictureFrame(spec, picture, widthPx, heightPx) : spec,
	};
	if (!box || !content || !context.parseBlocks) return picture ? frame : undefined;
	const id = shape.getAttribute('id') ?? 'shape';
	return {
		...frame,
		textBoxContent: {
			blocks: context.parseBlocks(content, `vml${id}-`),
			...storyLayout(shape, box),
		},
	};
}
