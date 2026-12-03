import { parseVmlColor, parseVmlOpacity } from '../color/vml-color';
import type { DrawingLine } from '../drawingml/types';
import { parseCssDeclarations } from '../text/html-tokens';
import { EMU_PER_PIXEL } from '../units/constants';
import { first } from '../xml/index';
import type { InlineImage } from './inline-model';
import { vmlFloat, vmlLengthPx, VML_NS } from './vml-placement';
import type { XmlElement } from './xml';

function point(value: string | null): { x: number; y: number } | undefined {
	const [x, y, extra] = value?.trim().split(/\s*,\s*|\s+/) ?? [];
	if (!x || !y || extra !== undefined) return undefined;
	return { x: vmlLengthPx(x), y: vmlLengthPx(y) };
}

function lineStyle(node: XmlElement): DrawingLine {
	const stroke = first(node, 'stroke', VML_NS);
	const weight = node.getAttribute('strokeweight');
	const widthEmu = weight ? Math.max(0, vmlLengthPx(weight) * EMU_PER_PIXEL) : EMU_PER_PIXEL;
	const color = stroke?.getAttribute('color') || node.getAttribute('strokecolor') || '';
	const painted = !/^(?:f|false|0)$/i.test(
		stroke?.getAttribute('on') || node.getAttribute('stroked') || '',
	);
	if (!painted || color.toLowerCase() === 'none' || widthEmu === 0)
		return { widthEmu, fill: { kind: 'none' } };
	const opacity = parseVmlOpacity(stroke?.getAttribute('opacity') ?? '');
	return {
		widthEmu,
		fill: {
			kind: 'solid',
			color: {
				kind: 'srgb',
				value: (parseVmlColor(color) ?? '#000000').slice(1),
				transforms:
					opacity === undefined
						? []
						: [{ name: 'alpha', value: String(Math.round(opacity * 100000)) }],
			},
		},
	};
}

/** A top-level VML line uses its endpoints for the shape extent and its anchor offsets. */
export function parseVmlLine(pict: XmlElement): InlineImage | undefined {
	const node = first(pict, 'line', VML_NS);
	if (!node) return undefined;
	const from = point(node.getAttribute('from'));
	const to = point(node.getAttribute('to'));
	if (!from || !to) return undefined;
	const style = parseCssDeclarations(node.getAttribute('style') ?? '');
	const flips = style.get('flip')?.toLowerCase().split(/\s+/) ?? [];
	const reversedX = to.x < from.x;
	const reversedY = to.y < from.y;
	const placement = vmlFloat(node)?.placement;
	if (placement) {
		if (!placement.align) placement.offsetXPx = (placement.offsetXPx ?? 0) + Math.min(from.x, to.x);
		if (!placement.alignV)
			placement.offsetYPx = (placement.offsetYPx ?? 0) + Math.min(from.y, to.y);
	}
	return {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx: Math.abs(to.x - from.x),
		heightPx: Math.abs(to.y - from.y),
		...(placement ? { anchored: true, placement } : {}),
		shape: {
			preset: 'line',
			editable: false,
			line: lineStyle(node),
			flipH: flips.includes('x') !== reversedX,
			flipV: flips.includes('y') !== reversedY,
		},
	};
}
