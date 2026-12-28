import type { VisioStyle } from './model';
import { number, type Cells, type Report } from './sheet';

/**
 * MS-VSDX 2.4.4.170 names cached cap 0 Rounded, 1 Square, and 2 Extended:
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/b08a8361-c0c1-4d5f-8915-6810bcedfbc3
 */
export function lineCap(cells: Cells, report: Report): VisioStyle['lineCap'] {
	const cell = cells.get('LineCap');
	if (!cell) return undefined;
	if (cell.value === 'Themed') {
		// `theme-sheet.ts` has put the theme's cap here when there is one.
		report('unresolved-line-cap', 'The requested theme line cap could not be resolved.');
		return undefined;
	}
	if (cell.value !== undefined && cell.value.length > 128) {
		report('missing-cached-value', 'Cell LineCap exceeds the bounded numeric cache length.');
		return undefined;
	}
	const value = number(cells, 'LineCap', NaN, report);
	if (value === 0) return 'round';
	// Native Visio 16 SVG exports confirm the legacy names' endpoint mapping.
	if (value === 1 || value === 2) return value === 1 ? 'butt' : 'square';
	if (Number.isFinite(value))
		report('invalid-line-cap', 'The cached line cap is outside the supported enumeration.');
	return undefined;
}

/** CompoundType: Visio 16 draws any value but 1 to 4 as a plain line. */
export function lineCompound(cells: Cells): Pick<VisioStyle, 'lineCompound'> {
	const type = number(cells, 'CompoundType', 0, () => {});
	return [1, 2, 3, 4].includes(type) ? { lineCompound: type } : {};
}
