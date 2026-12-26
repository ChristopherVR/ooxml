import type { PptxElement } from '../core/types/elements';

/**
 * Whether an object may have effects beyond the plain shadow of a shape, so that `svg-objects.ts`
 * is worth loading. A table's effects can come from its style, which is only read there.
 */
export function mayHaveObjectEffects(el: PptxElement): boolean {
	switch (el.type) {
		case 'group':
			return el.groupEffectStyle !== undefined;
		case 'table':
			return !!(el.tableData?.tableEffects ?? el.tableData?.tableStyleId);
		case 'chart':
			return el.chartData?.elementFormats?.chartArea?.effects !== undefined;
		case 'smartArt':
			return !!(
				el.smartArtData?.chrome?.effects ??
				el.smartArtData?.drawingShapes?.some(({ effects }) => effects)
			);
		default: {
			const style = 'shapeStyle' in el ? el.shapeStyle : undefined;
			return !!(
				style &&
				(style.shadows?.length ||
					// The shadow of a shape without a fill is that of its text.
					(style.shadowColor && (style.fillMode === 'none' || !style.fillColor)) ||
					style.glowRadius ||
					style.innerShadowColor ||
					style.softEdgeRadius ||
					style.blurRadius ||
					style.reflectionStartOpacity ||
					style.reflectionEndPosition ||
					style.shadowScaleX ||
					style.shadowScaleY ||
					style.shadowSkewX ||
					style.shadowSkewY)
			);
		}
	}
}
