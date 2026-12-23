/** The lines and the margins of table cells. */
import type { CellBorderEdge } from '../../../index';
import { CELL_LINE_KEYS } from '../../../core/utils/table-cell-lines';
import { pixelsToPoints } from '../../tools/point-units';
import {
	CELL_MARGIN_KEYS,
	setCellBorder,
	setCellMargin,
	type CellBorderInput,
	type CellMarginSide,
} from '../../tools/table-cell-format';
import { DASH_STYLES, shownColor } from '../model/paint';
import type { CellModel } from '../model/tables';
import { ClientObject } from '../runtime/client-object';
import type { NavigationMember, ObjectMembers, PropertyMember } from '../runtime/object-types';
import { colorValue, numberValue } from '../runtime/values';

interface BorderModel extends CellModel {
	edge: CellBorderEdge;
}

const border = (model: BorderModel, line: CellBorderInput) =>
	setCellBorder(model.element.tableData, model.row, model.column, model.edge, line);

const lineOf = ({ cell, edge }: BorderModel) => {
	const keys: { width: string; color: string; dash?: string } = CELL_LINE_KEYS[edge];
	const style = (cell.style ?? {}) as Record<string, string | number | undefined>;
	return {
		width: style[keys.width] as number | undefined,
		color: style[keys.color] as string | undefined,
		dash: keys.dash === undefined ? undefined : (style[keys.dash] as string | undefined),
	};
};

/** One line of a cell. A property is null while the table style, not the cell, decides it. */
export class TableCellBorder extends ClientObject {
	declare color: string | null;
	/** A `ShapeLineDashStyle`. Diagonal lines are solid. */
	declare dashStyle: string | null;
	/** Points. */
	declare weight: number | null;

	static readonly members: ObjectMembers<BorderModel> = {
		properties: {
			color: {
				get: (model) => {
					const { color } = lineOf(model);
					return color === undefined ? null : shownColor(color);
				},
				set: (model, value) => border(model, { color: colorValue(value) }),
			},
			dashStyle: {
				get: (model) => {
					const { dash, color } = lineOf(model);
					return dash === undefined
						? color === undefined
							? null
							: 'Solid'
						: DASH_STYLES.name(dash);
				},
				set: (model, value) => border(model, { dash: DASH_STYLES.stored(value) }),
			},
			weight: {
				get: (model) => {
					const { width } = lineOf(model);
					return width === undefined ? null : pixelsToPoints(width);
				},
				set: (model, value) => {
					const weight = numberValue(value, 0, 1584);
					border(model, weight === 0 ? { none: true } : { weight });
				},
			},
		},
	};
}

const edge = (name: CellBorderEdge): NavigationMember<CellModel> => ({
	type: () => TableCellBorder,
	get: (model): BorderModel => ({ ...model, edge: name }),
});

export class TableCellBorders extends ClientObject {
	declare readonly bottom: TableCellBorder;
	declare readonly diagonalDown: TableCellBorder;
	declare readonly diagonalUp: TableCellBorder;
	declare readonly left: TableCellBorder;
	declare readonly right: TableCellBorder;
	declare readonly top: TableCellBorder;

	static readonly members: ObjectMembers<CellModel> = {
		properties: {},
		navigation: {
			bottom: edge('bottom'),
			diagonalDown: edge('diagonalDown'),
			diagonalUp: edge('diagonalUp'),
			left: edge('left'),
			right: edge('right'),
			top: edge('top'),
		},
	};
}

/** A cell margin in points. The defaults are those of `a:tcPr` (0.1 and 0.05 inch). */
const margin = (side: CellMarginSide, fallback: number): PropertyMember<CellModel> => ({
	get: ({ cell }) => {
		const pixels = cell.style?.[CELL_MARGIN_KEYS[side]];
		return pixels === undefined ? fallback : pixelsToPoints(pixels);
	},
	set: ({ element, row, column }, value) =>
		setCellMargin(element.tableData, row, column, side, numberValue(value, 0, 4000)),
});

export class TableCellMargins extends ClientObject {
	/** Points. */
	declare bottom: number;
	declare left: number;
	declare right: number;
	declare top: number;

	static readonly members: ObjectMembers<CellModel> = {
		properties: {
			bottom: margin('bottom', 3.6),
			left: margin('left', 7.2),
			right: margin('right', 7.2),
			top: margin('top', 3.6),
		},
	};
}
