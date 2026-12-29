import type { PptxTableCellAlpha } from '../types/table';

/** The opacity of `color`, when it is see-through. */
export function cellColorOpacity(
	color: string | undefined,
	alpha: PptxTableCellAlpha | undefined,
): number | undefined {
	return color !== undefined && alpha?.of === color && alpha.opacity < 1
		? Math.max(0, alpha.opacity)
		: undefined;
}

/** `color` as `rgba()` when it is see-through, else as it is. */
export function cellColorWithAlpha(color: string, alpha: PptxTableCellAlpha | undefined): string {
	const opacity = cellColorOpacity(color, alpha);
	const hex = /^#?([\da-f]{6})$/iu.exec(color)?.[1];
	if (opacity === undefined || !hex) return color;
	const value = Number.parseInt(hex, 16);
	return `rgba(${value >> 16}, ${(value >> 8) & 255}, ${value & 255}, ${opacity})`;
}
