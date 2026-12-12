import { parseCssDeclarations } from '../text/html-tokens';
import { EMU_PER_PIXEL } from '../units/constants';
import { elements, first, NS } from '../xml/index';
import type { DrawingContext } from './drawing';
import type { InlineImage, TextBoxContent } from './inline-model';
import type { GroupPicture, GroupShapeChild, ShapeSpec } from './shape-model';
import type { VmlTypeLookup } from '../drawingml/vml-types';
import { isVmlShape, vmlFloat, vmlLengthPx, vmlPictureCrop, VML_NS } from './vml-placement';
import { vmlShapeSpec, vmlShapeTypes, vmlTransform } from './vml-shape';
import { vmlLineGeometry } from './vml-line';
import { vmlAlignmentBounds } from './vml-alignment-bounds';
import { getR, type XmlElement } from './xml';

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

const textFrameOnly: ShapeSpec = {
	preset: 'rect',
	legacyVml: true,
	fill: { kind: 'none' },
	line: { fill: { kind: 'none' } },
};

type PictureResolver = (id: string) => GroupPicture | undefined;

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
		const data =
			first(child, 'imagedata', VML_NS) ?? (child.localName === 'image' ? child : undefined);
		if (data) {
			const id =
				getR(data, 'id') || data.getAttributeNS('urn:schemas-microsoft-com:office:office', 'relid');
			const picture = id && resolve(id);
			const crop = vmlPictureCrop(data);
			const altText = child.getAttribute('alt') || data.getAttribute('title');
			if (picture)
				children.push({
					...frame,
					picture: {
						...picture,
						transform: vmlTransform(child),
						...(crop && { pictureFill: { kind: 'picture', crop } }),
						...(altText && { altText }),
						...(child.localName === 'oval' && { geometry: { preset: 'ellipse' } }),
					},
				});
			if (picture || !first(child, 'textbox', VML_NS)) continue;
		}
		const box = first(child, 'textbox', VML_NS);
		const content = box && first(box, 'txbxContent', NS.w);
		const text =
			content &&
			Array.from(content.getElementsByTagNameNS(NS.w, 'p'), (p) =>
				Array.from(p.getElementsByTagNameNS(NS.w, 't'), (t) => t.textContent ?? '').join(''),
			);
		const shape = vmlShapeSpec(child, lookup);
		if (!shape && !content) continue;
		const blocks = content && context.parseBlocks?.(content, childPrefix);
		if (blocks?.length || text?.some(Boolean)) hasText = true;
		children.push({
			...frame,
			...(blocks && box && { textBoxContent: { blocks, ...textBoxInsets(box) } }),
			shape: { ...(shape ?? textFrameOnly), ...(text ? { text } : {}) },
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
	if (!shape || !context.parseBlocks) return undefined;
	const box = first(shape, 'textbox', VML_NS);
	const content = box && first(box, 'txbxContent', NS.w);
	if (!box || !content) return undefined;
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	const floating = vmlFloat(shape);
	const widthPx = floating?.widthPx ?? vmlLengthPx(style.get('width'));
	const heightPx = floating?.heightPx ?? vmlLengthPx(style.get('height'));
	if (!(widthPx > 0 && heightPx > 0)) return undefined;
	const artwork = vmlShapeSpec(shape, vmlShapeTypes(pict));
	const id = shape.getAttribute('id') ?? 'shape';
	const textboxStyle = parseCssDeclarations(box.getAttribute('style') ?? '');
	const layoutFlow = textboxStyle.get('layout-flow')?.toLowerCase();
	const vertical =
		layoutFlow === 'vertical' || layoutFlow === 'vertical-ideographic' ? 'vert' : undefined;
	const anchorStyle = (
		style.get('v-text-anchor') ?? textboxStyle.get('v-text-anchor')
	)?.toLowerCase();
	const anchor = anchorStyle === 'middle' ? 'ctr' : anchorStyle === 'bottom' ? 'b' : undefined;
	return {
		relId: '',
		partName: '',
		contentType: '',
		widthPx,
		heightPx,
		...(floating?.anchored ? { anchored: true, vmlFloat: true } : {}),
		...(floating?.placement ? { placement: floating.placement } : {}),
		...(!artwork ? { unsupported: 'Legacy VML text box outline' } : {}),
		shape: artwork ?? textFrameOnly,
		textBoxContent: {
			blocks: context.parseBlocks(content, `vml${id}-`),
			...textBoxInsets(box),
			...(vertical ? { vertical } : {}),
			...(anchor ? { anchor } : {}),
			...(style.get('mso-wrap-style')?.toLowerCase() === 'none' ? { wrap: 'none' as const } : {}),
		},
	};
}
