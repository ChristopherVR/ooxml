/**
 * Theme colours in a new chart part. The chart model holds resolved hex colours, and the maker of
 * a new chart says which of them stand for theme colours (`PptxChartData.themeColors`).
 *
 * @module utils/chart-new-part-theme-colors
 */
import type { ChartSpace } from '../../../chart/index';
import type { DrawingColor } from '../../../drawingml/types';
import type { PptxChartData, XmlObject } from '../types';
import { themeColorRefToXml } from '../color/theme-color-ref';
import { chartColorHex } from './chart-color-choice';

/** `space` with every such colour, in fills, lines and text, written as `a:schemeClr`. */
export function withThemeColors(
	space: ChartSpace,
	themeColors: PptxChartData['themeColors'],
): ChartSpace {
	if (!themeColors) return space;
	const schemes = new Map(
		Object.entries(themeColors).map(([hex, ref]) => {
			const { '@_val': value, ...adjust } = themeColorRefToXml(ref);
			const transforms = Object.entries(adjust).map(([name, node]) => ({
				name: name.slice(2),
				value: String((node as XmlObject)['@_val']),
			}));
			return [chartColorHex(hex), { value: String(value), transforms }];
		}),
	);
	const visit = (node: unknown): unknown => {
		if (Array.isArray(node)) return node.map(visit);
		if (!node || typeof node !== 'object') return node;
		const color = node as Partial<DrawingColor>;
		const scheme =
			color.kind === 'srgb' && typeof color.value === 'string'
				? schemes.get(chartColorHex(color.value))
				: undefined;
		if (scheme)
			return {
				kind: 'scheme',
				value: scheme.value,
				transforms: [...scheme.transforms, ...(color.transforms ?? [])],
			} satisfies DrawingColor;
		return Object.fromEntries(Object.entries(node).map(([key, value]) => [key, visit(value)]));
	};
	return visit(space) as ChartSpace;
}
