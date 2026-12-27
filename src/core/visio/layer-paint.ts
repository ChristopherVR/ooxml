import { clampUnitInterval } from '../color/color-primitives';
import type { VisioLayer, VisioOwnPaint, VisioStyle, VisioText } from './model';
import { number, sectionRows, type Cells, type Sheet } from './sheet';

/**
 * The layer whose color a shape takes. Visio gives it only when all the layers of the shape have the
 * same one, hidden layers included, and tells a palette index from the same color given by value.
 * The transparency is that of the first. IDs without a layer on the page do not count.
 */
function paintLayer(
	members: readonly string[],
	layers: ReadonlyMap<string, VisioLayer>,
): VisioLayer | undefined {
	let first: VisioLayer | undefined;
	for (const id of members) {
		const layer = layers.get(id);
		if (!layer) continue;
		first ??= layer;
		if (
			layer.color?.toLowerCase() !== first.color?.toLowerCase() ||
			layer.colorIndex !== first.colorIndex
		)
			return undefined;
	}
	return first;
}

/**
 * The cells of a shape as Visio 16 paints them on a colored layer, without modifying source or
 * inherited sheets (`layer-paint-native.md`). Lines, text and the foreground of a pattern take the
 * color of the layer; what is behind them turns white, or black on a white layer.
 */
export function layerPaintSheet(
	sheet: Sheet,
	members: readonly string[],
	layers: ReadonlyMap<string, VisioLayer>,
): Sheet {
	const layer = paintLayer(members, layers);
	if (!layer?.color) return sheet;
	const transparency = 1 - clampUnitInterval(layer.colorOpacity ?? 1);
	const paintCells = (original: Cells, foreground: string): Cells => {
		const cells = new Map(original);
		cells.set('Color', { value: foreground });
		cells.set('ColorTrans', { value: String(transparency) });
		return cells;
	};
	const cells = new Map(sheet.cells);
	const background = layer.color.toLowerCase() === '#ffffff' ? '#000000' : '#ffffff';
	const pattern = number(cells, 'FillPattern', 1);
	// A gradient that is on is painted as a solid fill, whatever pattern lies under it. Only one the
	// drawing defines (254) stays, and shows this fill where it cannot be drawn.
	const gradient = number(cells, 'FillGradientEnabled', 0) === 1;
	if (gradient && pattern !== 254) cells.set('FillPattern', { value: '1' });
	for (const [name, value] of [
		['LineColor', layer.color],
		['LineColorTrans', String(transparency)],
		['FillForegnd', gradient || pattern <= 1 ? background : layer.color],
		['FillBkgnd', background],
		['FillForegndTrans', String(transparency)],
		['FillBkgndTrans', String(transparency)],
		['FillGradientEnabled', '0'],
		['LineGradientEnabled', '0'],
	])
		cells.set(name!, { value: value! });
	const backdrop = cells.get('TextBkgnd')?.value ?? '0';
	// A text background that is entirely clear stays so; any other takes the layer's transparency.
	if (backdrop !== '0' && backdrop !== '255' && number(cells, 'TextBkgndTrans', 0) < 1) {
		cells.set('TextBkgnd', { value: background });
		cells.set('TextBkgndTrans', { value: String(transparency) });
	}
	const sections = new Map(sheet.sections);
	for (const [key, section] of sections) {
		if (section.name !== 'Character' || section.deleted) continue;
		sections.set(key, {
			...section,
			rows: new Map(
				[...section.rows].map(([key, row]) => [
					key,
					{
						...row,
						cells: paintCells(row.cells, layer.color!),
					},
				]),
			),
		});
	}
	if (!sectionRows({ cells, sections }, 'Character').some((row) => row.index === '0'))
		sections.set('Character:0', {
			name: 'Character',
			index: '0',
			cells: new Map(),
			deleted: false,
			rows: new Map([
				...(sections.get('Character:0')?.rows ?? []),
				[
					'0',
					{
						index: '0',
						type: '',
						deleted: false,
						cells: paintCells(new Map(), layer.color),
					},
				],
			]),
		});
	return { cells, sections };
}

/** What `VisioShape.ownPaint` keeps of a shape read from its own cells. */
export function ownPaint(style: VisioStyle, text: VisioText): VisioOwnPaint {
	const { color, opacity, backgroundColor, backgroundOpacity } = text;
	return {
		style,
		text: {
			color,
			...(opacity === undefined ? {} : { opacity }),
			...(backgroundColor === undefined ? {} : { backgroundColor }),
			...(backgroundOpacity === undefined ? {} : { backgroundOpacity }),
		},
		runs: text.runs.map(({ color, opacity }) => ({
			color,
			...(opacity === undefined ? {} : { opacity }),
		})),
	};
}
