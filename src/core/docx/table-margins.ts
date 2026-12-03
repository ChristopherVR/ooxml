// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { Table } from './model';
import type { TableCellMargins, TableStyleCatalog } from './table-model';
import { cachedResolver, chainResolver, defaultStyleId, mergeDefined } from './style-inheritance';

/** Each style's margins through its chain, nearest defined side first, per catalog. */
const marginResolvers = new WeakMap<
	object,
	(id: string | undefined) => TableCellMargins | undefined
>();
import { first, getW, type XmlElement } from './xml';
import { parseSignedTwips } from './simple-types';
import { signedTwips, type SignedTwips } from './units';

/** Cell margins from `w:tcMar` or `w:tblCellMar`, in twips (`start`/`end` read as left/right). */
export function parseCellMargins(element: XmlElement | undefined): TableCellMargins | undefined {
	if (!element) return undefined;
	const parsed: TableCellMargins = {};
	for (const [side, logical] of [
		['top', 'top'],
		['bottom', 'bottom'],
		['left', 'start'],
		['right', 'end'],
	] as const) {
		const edge = first(element, logical) ?? first(element, side);
		const type = getW(edge, 'type') ?? 'dxa';
		const value =
			type === 'nil'
				? parseSignedTwips('0')
				: type === 'dxa'
					? parseSignedTwips(getW(edge, 'w'))
					: undefined;
		if (value !== undefined) parsed[side] = value;
	}
	return Object.keys(parsed).length ? parsed : undefined;
}

const SIDES = ['top', 'right', 'bottom', 'left'] as const;
type Margins = Record<(typeof SIDES)[number], SignedTwips>;

/** Word's built-in Normal Table margins, for programmatic models without a style catalog. */
const BUILT_IN: Margins = {
	top: signedTwips(0),
	right: signedTwips(108),
	bottom: signedTwips(0),
	left: signedTwips(108),
};

/**
 * A table's default cell margins, side by side: its own `w:tblCellMar`, then its table style and
 * the styles that one is based on, then the document's default table style and its chain
 * (measured, `__fixtures__/table-autofit/style-*`). Missing margins in a resolved table style
 * default to zero. Word uses 10 twips horizontally when neither a named nor a default table
 * style resolves, and 108 twips when the document has no styles part.
 */
export function resolveTableCellMargins(
	table: Pick<Table, 'cellMargins' | 'style'>,
	catalog: TableStyleCatalog | undefined,
): Margins {
	if (!catalog) return { ...BUILT_IN, ...table.cellMargins };
	const chainMargins = cachedResolver(marginResolvers, catalog.styles, () =>
		chainResolver(catalog.styles, (style) => style.cellMargins, mergeDefined, {}),
	);
	const named = chainMargins(table.style || undefined);
	const defaultMargins = chainMargins(defaultStyleId(catalog.styles));
	const layers = [table.cellMargins, named, defaultMargins];
	const horizontal = signedTwips(named || defaultMargins ? 0 : 10);
	const result: Margins = {
		top: signedTwips(0),
		right: horizontal,
		bottom: signedTwips(0),
		left: horizontal,
	};
	for (const side of SIDES) {
		const value = layers.find((layer) => layer?.[side] !== undefined)?.[side];
		if (value !== undefined) result[side] = value;
	}
	return result;
}
