import { vmlSolidPaint } from '../drawingml/vml-fill';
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
	return {
		widthEmu,
		fill: vmlSolidPaint(color, '#000000', true, stroke?.getAttribute('opacity')),
	};
}

export function vmlLineGeometry(node: XmlElement) {
	const from = point(node.getAttribute('from'));
	const to = point(node.getAttribute('to'));
	if (!from || !to) return;
	const style = parseCssDeclarations(node.getAttribute('style') ?? '');
	const flips = style.get('flip')?.toLowerCase() ?? '';
	return {
		xPx: Math.min(from.x, to.x),
		yPx: Math.min(from.y, to.y),
		widthPx: Math.abs(to.x - from.x),
		heightPx: Math.abs(to.y - from.y),
		shape: {
			preset: 'line',
			editable: false,
			line: lineStyle(node),
			flipH: flips.includes('x') !== to.x < from.x,
			flipV: flips.includes('y') !== to.y < from.y,
		},
	};
}

/** A top-level VML line uses its endpoints for the shape extent and its anchor offsets. */
export function parseVmlLine(pict: XmlElement): InlineImage | undefined {
	const node = first(pict, 'line', VML_NS);
	if (!node) return undefined;
	const geometry = vmlLineGeometry(node);
	if (!geometry) return;
	const placement = vmlFloat(node)?.placement;
	if (placement) {
		if (!placement.align) placement.offsetXPx = (placement.offsetXPx ?? 0) + geometry.xPx;
		if (!placement.alignV) placement.offsetYPx = (placement.offsetYPx ?? 0) + geometry.yPx;
	}
	return {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx: geometry.widthPx,
		heightPx: geometry.heightPx,
		...(placement ? { anchored: true, placement } : {}),
		shape: geometry.shape,
	};
}
