/**
 * The sheet a shape is painted from: a copy in which each paint cell that says `Themed` holds the
 * value Visio 16 gives it, so that every reader of the paint (fills, gradients, hatches, dashes,
 * arrowheads, rounded corners) sees plain values and a cell the shape sets itself still wins, cell
 * by cell. Only painting uses the copy: editing and saving keep the sheet with its `Themed` cells.
 */
import { sectionRows, type Cells, type Report, type Row, type Sheet } from './sheet';
import { GRADIENT_ROWS, type ThemeGradient } from './theme-gradient';
import { themePaint, type ThemePaint } from './theme-paint';
import { rootThemeSelected, type ThemeResources } from './theme-resolve';

const THEMED = 'Themed';
type Values = Readonly<Record<string, string | number | undefined>>;

/** `cells` with its themed cells of `values` filled in; with `missing`, absent ones as well. */
function substitute(cells: Cells, values: Values, missing = false): Cells {
	let result = cells;
	for (const [name, value] of Object.entries(values)) {
		const cell = cells.get(name);
		if (value === undefined || (cell ? cell.value !== THEMED : !missing)) continue;
		if (result === cells) result = new Map(cells);
		result.set(name, { ...cell, value: String(value) });
	}
	return result;
}

function plainValues({ fill, line }: ThemePaint): Values {
	return {
		...(fill
			? {
					FillForegnd: fill.color,
					FillBkgnd: fill.background,
					FillPattern: fill.pattern,
					FillForegndTrans: fill.transparency,
					FillBkgndTrans: fill.backgroundTransparency,
					FillGradientEnabled: fill.gradient ? 1 : 0,
				}
			: {}),
		...(line
			? {
					LineColor: line.color,
					LineColorTrans: line.transparency,
					LineWeight: line.weight,
					LinePattern: line.pattern,
					LineCap: line.cap,
					Rounding: line.rounding,
					BeginArrow: line.arrows.begin,
					BeginArrowSize: line.arrows.beginSize,
					EndArrow: line.arrows.end,
					EndArrowSize: line.arrows.endSize,
					LineGradientEnabled: line.gradient ? 1 : 0,
				}
			: {}),
	};
}

/** The stop a themed row has where the theme gives none: the root style's only one, white at 0. */
function rootStop(resources: ThemeResources, section: string): Values {
	const cells = resources.rootSheet && sectionRows(resources.rootSheet, section)[0]?.cells;
	const saved = (name: string, fallback: string) => {
		const value = cells?.get(name)?.value;
		return value === undefined || value === THEMED ? fallback : value;
	};
	return {
		GradientStopColor: saved('GradientStopColor', '#ffffff'),
		GradientStopColorTrans: saved('GradientStopColorTrans', '0'),
		GradientStopPosition: saved('GradientStopPosition', '0'),
	};
}

/**
 * Resolve the gradient of `sheet` (whose GradientEnabled is on). All ten rows count, up to the
 * first that lies before the one above it; fewer than two leave nothing to paint, and rows that
 * all lie at 0 paint the last one's colour.
 */
function gradientSheet(
	sheet: Sheet,
	paint: 'Fill' | 'Line',
	gradient: ThemeGradient | undefined,
	resources: ThemeResources,
): Sheet {
	const name = `${paint}Gradient`;
	const settings: Values = {
		[`${name}Dir`]: gradient?.direction ?? 0,
		[`${name}Angle`]: gradient?.angle ?? Math.PI / 2,
		RotateGradientWithShape: (gradient?.rotates ?? true) ? 1 : 0,
		UseGroupGradient: 0,
	};
	const saved = new Map(sectionRows(sheet, name).map((row) => [row.index, row]));
	const root = rootStop(resources, name);
	const rows: Row[] = [];
	let last = 0;
	for (let index = 0; index < GRADIENT_ROWS; index++) {
		const key = String(index);
		const row = saved.get(key);
		// A row missing between others was deleted; without any, all are the theme's.
		if (!row && saved.size) continue;
		const stop = gradient?.stops[index];
		const cells = substitute(
			row?.cells ?? new Map(),
			stop
				? {
						GradientStopColor: stop.color,
						GradientStopColorTrans: stop.transparency,
						GradientStopPosition: stop.position,
					}
				: root,
			true,
		);
		const position = Number(cells.get('GradientStopPosition')?.value);
		if (position < last) break;
		last = position;
		rows.push({ index: key, type: '', deleted: false, ...row, cells });
	}
	let cells = substitute(sheet.cells, settings, true);
	if (rows.length < 2 || last === 0) {
		const only = rows.length < 2 ? undefined : rows.at(-1)!.cells;
		cells = new Map(cells);
		cells.set(`${name}Enabled`, { value: '0' });
		cells.set(`${paint}Pattern`, { value: only ? '1' : '0' });
		if (only) {
			cells.set(paint === 'Fill' ? 'FillForegnd' : 'LineColor', only.get('GradientStopColor')!);
			cells.set(
				paint === 'Fill' ? 'FillForegndTrans' : 'LineColorTrans',
				only.get('GradientStopColorTrans')!,
			);
		}
	}
	const sections = new Map([...sheet.sections].filter(([, section]) => section.name !== name));
	sections.set(`${name}:0`, {
		name,
		index: '0',
		cells: new Map(),
		deleted: false,
		rows: new Map(rows.map((row) => [row.index, row])),
	});
	return { cells, sections };
}

function characterSheet(sheet: Sheet, values: Values): Sheet {
	let sections = sheet.sections;
	for (const [key, section] of sheet.sections) {
		if (section.name !== 'Character' || section.deleted) continue;
		const rows = new Map(section.rows);
		for (const [index, row] of rows)
			rows.set(index, { ...row, cells: substitute(row.cells, values) });
		if (sections === sheet.sections) sections = new Map(sections);
		sections.set(key, { ...section, rows });
	}
	return sections === sheet.sections ? sheet : { cells: sheet.cells, sections };
}

/** Never changes `sheet`. Cells the theme does not resolve stay `Themed` for the readers to report. */
export function themeSheet(sheet: Sheet, resources: ThemeResources, report: Report): Sheet {
	if (!resources.themes?.length || rootThemeSelected(sheet.cells, resources)) return sheet;
	const paint = themePaint(sheet.cells, resources);
	let result = sheet;
	const values = plainValues(paint);
	// Older drawings have no FillGradientEnabled cell: a themed solid fill stands for the gradient.
	const old =
		!sheet.cells.has('FillGradientEnabled') &&
		sheet.cells.get('FillForegnd')?.value === THEMED &&
		(sheet.cells.get('FillPattern')?.value ?? '1') === '1';
	const cells = substitute(
		old ? new Map([...sheet.cells, ['FillGradientEnabled', { value: THEMED }]]) : sheet.cells,
		values,
	);
	if (cells !== sheet.cells) result = { cells, sections: sheet.sections };
	for (const [name, part] of [
		['Fill', paint.fill],
		['Line', paint.line],
	] as const) {
		const enabled = `${name}GradientEnabled`;
		const on = Number(result.cells.get(enabled)?.value) === 1;
		if (part?.gradient !== null) {
			if (part && on) result = gradientSheet(result, name, part.gradient, resources);
		} else if (on || old || sheet.cells.get(enabled)?.value === THEMED)
			report(
				'unsupported-theme-gradient',
				'A theme gradient uses something that is not understood; its Quick Style color is used.',
			);
	}
	return paint.font
		? characterSheet(result, { Color: paint.font.color, Style: paint.font.style, ColorTrans: 0 })
		: result;
}
