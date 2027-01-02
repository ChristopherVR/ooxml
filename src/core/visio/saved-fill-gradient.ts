import type { VisioFillGradient, VisioLinearGradient, VisioGeometry, VisioMatrix } from './model';
import { IDENTITY_AFFINE } from '../geometry/affine';
import { invertAffine } from '../geometry/affine-point';
import { placeGradient, visioGradientArea } from './gradient-area';
import type { VisioGradientSpan } from './group-gradient';
import { pathFillGradient } from './path-fill-gradient';
import { radialFillGradient } from './radial-fill-gradient';
import { regionFillGradient } from './region-fill-gradient';
import { number, sectionRows, type Cells, type Report, type Sheet } from './sheet';
import { linearGradientEndpoints } from './theme-gradient';
import { canUseVisioSigmaInterpolation } from './native-gradient-stops';

/**
 * Saved ShapeSheet gradients use radians and normalized [0,1] stop values.
 * Only complete local caches with supported geometry are accepted. A direction and a turning with the
 * shape that are saved nowhere have Visio's defaults, 0 and 1. Theme and
 * root-style substitution happen before this function; missing caches are not
 * inferred from formulas, legacy pattern numbers, or an unrelated theme.
 * A gradient that does not turn with its shape keeps its direction on the page, whatever turns or
 * mirrors the shape or the groups it is in (`toPage`), and spans the upright bounds of the outline
 * there. One that uses its group spans that (`span`). Its geometry is given in the shape's own
 * coordinates all the same.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/fill-gradient-section
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/e19c498a-5277-4add-9953-8b85cb2af250
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/64030657-ec1c-4bcd-adbb-701bb24004fa
 */
export function savedShapeGradient(
	sheet: Sheet,
	shapeWidth: number,
	shapeHeight: number,
	resolveColor: (cells: Cells) => string,
	report: Report,
	geometry: readonly VisioGeometry[] = [],
	paint: 'Fill' | 'Line' = 'Fill',
	toPage: VisioMatrix = IDENTITY_AFFINE,
	span?: VisioGradientSpan,
): VisioFillGradient | undefined {
	const cells = sheet.cells;
	if (number(cells, `${paint}GradientEnabled`, NaN) !== 1) return undefined;
	// Native explicit stops override the active theme stops; wholly themed tail
	// rows remain inherited placeholders and do not add colors to the gradient.
	const rows = sectionRows(sheet, `${paint}Gradient`)
		.filter(
			(row) =>
				row.cells.size === 0 || ![...row.cells.values()].every((cell) => cell.value === 'Themed'),
		)
		.slice(0, 10);
	// Pure theme placeholders belong to the DrawingML theme resolver.
	if (!rows.some((row) => [...row.cells.values()].some((cell) => cell.value !== 'Themed')))
		return undefined;
	const reject = () => {
		report(
			`unsupported-saved-${paint.toLowerCase()}-gradient`,
			`The saved ${paint.toLowerCase()} gradient has incomplete or unsupported settings; its foreground color is used.`,
		);
		return undefined;
	};
	const angle = number(cells, `${paint}GradientAngle`, NaN);
	const saved = (name: string, fallback: number) =>
		number(cells, name, paint === 'Fill' && !cells.has(name) ? fallback : NaN);
	const savedDirection = saved(`${paint}GradientDir`, 0);
	// Visio follows the outlines of the group; the rectangular one from the middle comes close.
	const direction = span && savedDirection === 13 ? 10 : savedDirection;
	const turns = saved('RotateGradientWithShape', 1);
	const wrapped = ((angle % (2 * Math.PI)) + 2 * Math.PI) % (2 * Math.PI);
	// Native raster paint uses physical projection. Stroke descriptors retain
	// normalized angles until the renderer supplies the physical line-width margin.
	const quarter = Math.round(wrapped / (Math.PI / 2));
	const orthogonal = Math.abs(wrapped - quarter * (Math.PI / 2)) < 1e-12;
	// A line gradient turns with its shape here (beside a fill gradient Visio shifts and wraps its
	// colors instead), and direction 13 follows the outline.
	const turn =
		span?.turn ??
		(paint === 'Fill' && turns === 0 && direction !== 13 ? turnOf(toPage) : undefined);
	const back = turn && invertAffine(turn);
	// Next to a fill gradient, a line gradient leaves out the sections without a line and its width.
	const beside = paint === 'Line' && number(cells, 'FillGradientEnabled', 0) === 1;
	const sections = paint === 'Fill' ? 'fill' : beside ? 'stroke' : 'all';
	const area = span?.area ?? visioGradientArea(geometry, sections, shapeWidth, shapeHeight, turn),
		{ width, height } = area;
	if (
		!Number.isFinite(width) ||
		!Number.isFinite(height) ||
		width < 0 ||
		height < 0 ||
		(paint === 'Fill' ? width === 0 || height === 0 : width === 0 && height === 0) ||
		(direction === 0 && !Number.isFinite(angle)) ||
		!Number.isInteger(direction) ||
		direction < 0 ||
		direction > 13 ||
		![0, 1].includes(turns) ||
		(turn && !back) ||
		![0, 1].includes(number(cells, 'UseGroupGradient', NaN))
	)
		return reject();
	// Visio uses only the first ten active stop rows, and of these the ones before the first that goes
	// back. Do not sort stop positions: coincident stops are meaningful.
	if (rows.length < 2) return reject();
	const stops: VisioLinearGradient['stops'] = [];
	for (const row of rows) {
		const offset = number(row.cells, 'GradientStopPosition', NaN);
		const transparency = number(row.cells, 'GradientStopColorTrans', NaN);
		const value = row.cells.get('GradientStopColor')?.value;
		if (
			!Number.isFinite(offset) ||
			offset < 0 ||
			offset > 1 ||
			!Number.isFinite(transparency) ||
			transparency < 0 ||
			transparency > 1 ||
			!value ||
			value === 'Themed'
		)
			return reject();
		const color = resolveColor(row.cells);
		if (!color) return reject();
		if (offset < (stops.at(-1)?.offset ?? 0)) break;
		stops.push({ offset, color, opacity: 1 - transparency });
	}
	if (stops.length < 2) return reject();
	const bounds = [area.x, area.y, width, height] as const;
	const spanned = <T extends VisioFillGradient>(gradient: T | undefined): T | undefined =>
		gradient && { ...gradient, bounds, ...(beside && { inside: true }) };
	const shaped: VisioFillGradient | undefined =
		paint === 'Line' && direction !== 0
			? // Along a line, the path gradient is the round one.
				direction >= 8 && direction !== 13
				? spanned(regionFillGradient(direction, stops))
				: spanned(radialFillGradient(direction === 13 ? 3 : direction, stops))
			: turn && back && direction >= 8 && direction !== 13
				? { ...regionFillGradient(direction, stops)!, bounds, turn: back }
				: direction === 13
					? pathFillGradient(geometry, width, height, stops)
					: direction >= 8
						? regionFillGradient(direction, stops)
						: direction !== 0
							? radialFillGradient(direction, stops, [width, height])
							: {
									type: 'linear',
									...((orthogonal && width > 0 && height > 0) || paint === 'Fill'
										? linearGradientEndpoints(
												width,
												height,
												orthogonal
													? (quarter % 4) * 90 * 60_000
													: (wrapped * 180 * 60_000) / Math.PI,
											)
										: {
												start: [0, 1] as const,
												end: [1, 1] as const,
												boundingBoxAngle: -Math.round((wrapped * 180 * 1e10) / Math.PI) / 1e10,
												bounds,
											}),
									...(beside && { inside: true }),
									stops,
								};
	if (!shaped) return reject();
	if (
		beside &&
		direction === 0 &&
		Math.abs(Math.cos(wrapped)) * width + Math.abs(Math.sin(wrapped)) * height <= 1e-9
	) {
		// Without the width, a gradient across a straight line has no length: Visio paints its first stop.
		delete shaped.inside;
		shaped.stops = stops.map((stop) => ({ ...stops[0]!, offset: stop.offset }));
	}
	const gradient = placeGradient(shaped, area, back);
	if (canUseVisioSigmaInterpolation(gradient)) gradient.interpolation = 'sigma-gamma22';
	return gradient;
}

/** Where a shape is turned to on the page, without its place; undefined when it is not. */
function turnOf([a, b, c, d]: VisioMatrix): VisioMatrix | undefined {
	const same = [a - 1, b, c, d - 1].every((value) => Math.abs(value) < 1e-9);
	return same ? undefined : [a, b, c, d, 0, 0];
}

const hasSection = (sheet: Sheet | undefined, name: string) =>
	[...(sheet?.sections.values() ?? [])].some((section) => section.name === name);

/** Whether the second stop of a gradient goes back: Visio then has one stop left, and paints nothing. */
export function secondStopGoesBack(sheet: Sheet, paint: 'Fill' | 'Line'): boolean {
	if (number(sheet.cells, `${paint}GradientEnabled`, 0) !== 1) return false;
	const [first, second] = sectionRows(sheet, `${paint}Gradient`).map((row) =>
		number(row.cells, 'GradientStopPosition', NaN),
	);
	return second! < first!;
}

/**
 * The only stop of a gradient where no theme gives the others: Visio 16 paints with its color. A
 * gradient whose other stops are deleted has nothing to blend and paints nothing (`none`), and one
 * without any leaves out the fill and the line both (`nothing`).
 */
export function onlyStop(
	sheet: Sheet,
	paint: 'Fill' | 'Line',
	/** The root style, whose stop every shape has that does not delete it. */
	root: Sheet | undefined,
): Cells | 'none' | 'nothing' | undefined {
	if (number(sheet.cells, `${paint}GradientEnabled`, 0) !== 1) return undefined;
	const name = `${paint}Gradient`;
	const rows = sectionRows(sheet, name);
	if (!rows.length)
		return hasSection(sheet, name) && hasSection(root, name) ? 'nothing' : undefined;
	const saved = rows.filter((row) => row.cells.get('GradientStopColor')?.value !== 'Themed');
	if (saved.length !== 1) return undefined;
	return rows.length === 1 ? 'none' : saved[0]!.cells;
}

export { savedShapeGradient as savedFillGradient };
