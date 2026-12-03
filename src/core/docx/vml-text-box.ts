import type { DrawingFill } from '../drawingml/types';
import { parseCssColorHex, parseCssDeclarations } from '../text/html-tokens';
import { elements, first, NS } from '../xml/index';
import type { DrawingContext } from './drawing';
import type { InlineImage, TextBoxContent } from './inline-model';
import type { GroupShapeChild, ShapeSpec } from './shape-model';
import { vmlFloat, vmlLengthPx, VML_NS } from './vml-placement';
import type { XmlElement } from './xml';

const OFFICE_NS = 'urn:schemas-microsoft-com:office:office';
const PIXEL_EMU = 9525;
const PRESETS = new Map([
	['rect', 'rect'],
	['roundrect', 'roundRect'],
	['oval', 'ellipse'],
	['1', 'rect'],
	['2', 'roundRect'],
	['3', 'ellipse'],
	['202', 'rect'],
]);
const off = (input: string | null | undefined): boolean => /^(?:f|false|0)$/i.test(input ?? '');
const isVmlShape = (element: XmlElement): boolean =>
	element.namespaceURI === VML_NS && /^(?:rect|roundrect|oval|shape)$/.test(element.localName);

function paint(color: string | null | undefined, fallback: string, enabled: boolean): DrawingFill {
	if (!enabled || color?.toLowerCase() === 'none') return { kind: 'none' };
	return {
		kind: 'solid',
		color: { kind: 'srgb', value: parseCssColorHex(color ?? '') ?? fallback, transforms: [] },
	};
}

function textBoxInsets(box: XmlElement): Partial<TextBoxContent> {
	const inset = box.getAttribute('inset')?.split(',');
	if (!inset?.length || inset.length !== 4) return {};
	const [left, top, right, bottom] = inset.map((value) =>
		Math.max(0, Math.round(vmlLengthPx(value) * PIXEL_EMU)),
	);
	return {
		insetLeftEmu: left!,
		insetTopEmu: top!,
		insetRightEmu: right!,
		insetBottomEmu: bottom!,
	};
}

function shapeStyle(shape: XmlElement): ShapeSpec | undefined {
	const type =
		shape.getAttributeNS(OFFICE_NS, 'spt') ||
		/_t(\d+)$/.exec(shape.getAttribute('type') ?? '')?.[1];
	const preset = PRESETS.get(shape.localName) ?? PRESETS.get(type ?? '');
	if (!preset) return undefined;
	const fill = first(shape, 'fill', VML_NS);
	const stroke = first(shape, 'stroke', VML_NS);
	return {
		preset,
		fill: paint(
			fill?.getAttribute('color') ?? shape.getAttribute('fillcolor'),
			'FFFFFF',
			!off(shape.getAttribute('filled')) && !off(fill?.getAttribute('on')),
		),
		line: {
			widthEmu: Math.max(
				0,
				vmlLengthPx(shape.getAttribute('strokeweight') ?? '0.75pt') * PIXEL_EMU,
			),
			fill: paint(
				stroke?.getAttribute('color') ?? shape.getAttribute('strokecolor'),
				'000000',
				!off(shape.getAttribute('stroked')) && !off(stroke?.getAttribute('on')),
			),
		},
	};
}

const textFrameOnly: ShapeSpec = {
	preset: 'rect',
	fill: { kind: 'none' },
	line: { fill: { kind: 'none' } },
};

function vmlGroupWithText(group: XmlElement): InlineImage | undefined {
	const [baseX = 0, baseY = 0] = (group.getAttribute('coordorigin') ?? '').split(',').map(Number);
	const [coordWidth, coordHeight] = (group.getAttribute('coordsize') ?? '21600,21600')
		.split(',')
		.map(Number);
	const style = parseCssDeclarations(group.getAttribute('style') ?? '');
	const widthPx = vmlLengthPx(style.get('width'));
	const heightPx = vmlLengthPx(style.get('height'));
	if (!coordWidth || !coordHeight || widthPx <= 0 || heightPx <= 0) return undefined;
	const scaleX = widthPx / coordWidth;
	const scaleY = heightPx / coordHeight;
	const children: GroupShapeChild[] = [];
	let hasText = false;
	for (const child of elements(group).filter(isVmlShape)) {
		const box = first(child, 'textbox', VML_NS);
		const content = box && first(box, 'txbxContent', NS.w);
		const text =
			content &&
			Array.from(content.getElementsByTagNameNS(NS.w, 'p'), (p) =>
				Array.from(p.getElementsByTagNameNS(NS.w, 't'), (t) => t.textContent ?? '').join(''),
			);
		const shape = shapeStyle(child);
		if (!shape && !text?.some(Boolean)) continue;
		const pos = parseCssDeclarations(child.getAttribute('style') ?? '');
		const childWidth = vmlLengthPx(pos.get('width')) * scaleX;
		const childHeight = vmlLengthPx(pos.get('height')) * scaleY;
		if (childWidth <= 0 || childHeight <= 0) continue;
		if (text?.some(Boolean)) hasText = true;
		children.push({
			xPx: (vmlLengthPx(pos.get('left')) - baseX) * scaleX,
			yPx: (vmlLengthPx(pos.get('top')) - baseY) * scaleY,
			widthPx: childWidth,
			heightPx: childHeight,
			shape: { ...(shape ?? textFrameOnly), ...(text ? { text } : {}) },
		});
	}
	if (!hasText) return undefined;
	const floating = vmlFloat(group, group);
	return {
		relId: '',
		partName: '',
		contentType: '',
		widthPx,
		heightPx,
		...(floating?.anchored ? { anchored: true } : {}),
		...(floating?.placement ? { placement: floating.placement } : {}),
		unsupported: 'Legacy VML text box group',
		shape: { ...textFrameOnly, groupChildren: children },
	};
}

/** Read VML text-box stories through the same text and shape layout as a DrawingML box. */
export function parseVmlTextBox(
	pict: XmlElement,
	context: DrawingContext,
): InlineImage | undefined {
	const group = first(pict, 'group', VML_NS);
	if (group) return vmlGroupWithText(group);
	const shape = elements(pict).find(isVmlShape);
	if (!shape || !context.parseBlocks) return undefined;
	const box = first(shape, 'textbox', VML_NS);
	const content = box && first(box, 'txbxContent', NS.w);
	if (!box || !content) return undefined;
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	const floating = vmlFloat(shape, shape);
	const widthPx = floating?.widthPx ?? vmlLengthPx(style.get('width'));
	const heightPx = floating?.heightPx ?? vmlLengthPx(style.get('height'));
	if (!(widthPx > 0 && heightPx > 0)) return undefined;
	const artwork = shapeStyle(shape);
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
		...(floating?.anchored ? { anchored: true } : {}),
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
