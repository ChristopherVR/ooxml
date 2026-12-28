import type { VisioShape } from '../index';
import { VISIO_MAX_SHAPE_TEXT } from '../scene-limits';

export interface DetailBudget {
	rows: number;
	characters: number;
}
/** Runtime model checks prevent implicit DOM stringification of host-provided objects. */
export function assertShapeDetails(shape: VisioShape, budget: DetailBudget): void {
	const data = shape.shapeData ?? [],
		links = shape.hyperlinks ?? [];
	if (
		!Array.isArray(data) ||
		!Array.isArray(links) ||
		data.length + links.length > 1024 ||
		(budget.rows += data.length + links.length) > 100_000
	)
		throw new Error('The scene exceeds shape metadata row limits.');
	for (const value of [shape.screenTip, shape.accessibilityTitle, shape.alternativeText]) {
		if (value === undefined) continue;
		if (typeof value !== 'string' || value.length > VISIO_MAX_SHAPE_TEXT)
			throw new Error('The scene has invalid accessibility or ScreenTip text.');
		if ((budget.characters += value.length) > 5_000_000)
			throw new Error('The scene exceeds shape metadata string limits.');
	}
	assertConnectionDetails(shape);
	const strings = (record: Record<string, unknown>, names: readonly string[], required = false) => {
		for (const name of names)
			if ((required || record[name] !== undefined) && typeof record[name] !== 'string')
				throw new Error('The scene has invalid shape metadata text.');
	};
	const booleans = (record: Record<string, unknown>, names: readonly string[]) => {
		for (const name of names)
			if (record[name] !== undefined && typeof record[name] !== 'boolean')
				throw new Error('The scene has invalid shape metadata flags.');
	};
	const count = (record: object, skipTarget = false) => {
		const values = Object.entries(record);
		if (values.length > 32) throw new Error('The scene has excessive shape metadata fields.');
		for (const [name, value] of values) {
			if (skipTarget && name === 'target') continue;
			if (typeof value === 'string') {
				if (value.length > VISIO_MAX_SHAPE_TEXT || (budget.characters += value.length) > 5_000_000)
					throw new Error('The scene exceeds shape metadata string limits.');
			} else if (typeof value === 'number') {
				if (!Number.isFinite(value)) throw new Error('The scene has invalid numeric metadata.');
			} else if (value !== undefined && value !== null && typeof value !== 'boolean')
				throw new Error('The scene has invalid shape metadata values.');
		}
	};
	for (const row of data) {
		const record = row as unknown as Record<string, unknown>;
		strings(record, ['id', 'name', 'valueKind'], true);
		strings(record, [
			'label',
			'rawType',
			'rawValue',
			'unit',
			'error',
			'format',
			'prompt',
			'sortKey',
		]);
		booleans(record, ['invisible', 'dataLinked']);
		count(row);
	}
	for (const row of links) {
		const record = row as unknown as Record<string, unknown>;
		strings(record, ['id', 'name'], true);
		strings(record, ['description', 'address', 'subAddress', 'sortKey']);
		booleans(record, ['default', 'newWindow', 'invisible']);
		count(row, true);
		if (!row.target || typeof row.target !== 'object' || Array.isArray(row.target))
			throw new Error('The scene has invalid hyperlink metadata.');
		const target = row.target as unknown as Record<string, unknown>;
		const key =
			row.target.kind === 'external'
				? 'href'
				: row.target.kind === 'internal'
					? 'subAddress'
					: row.target.kind === 'unresolved'
						? 'reason'
						: undefined;
		if (!key) throw new Error('The scene has invalid hyperlink metadata.');
		strings(target, [key], true);
		count(row.target);
	}
}

const finitePoint = (value: unknown): boolean =>
	!!value &&
	typeof value === 'object' &&
	Number.isFinite((value as { x?: unknown }).x) &&
	Number.isFinite((value as { y?: unknown }).y);
/** Connection points, line ends and connector routes are plain bounded numbers and enums. */
function assertConnectionDetails(shape: VisioShape): void {
	for (const [value, maximum] of [
		[shape.lineJumpStyle, 9],
		[shape.lineJumpCode, 4],
		[shape.lineJumpDirectionX, 2],
		[shape.lineJumpDirectionY, 2],
	] as const)
		if (value !== undefined && (!Number.isInteger(value) || value < 0 || value > maximum))
			throw new Error('The scene has invalid connector jump settings.');
	const points = shape.connectionPoints;
	if (
		points !== undefined &&
		(!Array.isArray(points) ||
			points.length > 1024 ||
			points.some(
				(point) =>
					!finitePoint(point) ||
					!Number.isSafeInteger(point.index) ||
					point.index < 0 ||
					typeof point.inherited !== 'boolean',
			))
	)
		throw new Error('The scene has invalid connection points.');
	if (
		shape.lineEnds !== undefined &&
		(!finitePoint(shape.lineEnds?.begin) || !finitePoint(shape.lineEnds?.end))
	)
		throw new Error('The scene has invalid line ends.');
	if (
		shape.connectorRoute !== undefined &&
		!['right-angle', 'straight', 'curved'].includes(shape.connectorRoute)
	)
		throw new Error('The scene has an invalid connector route.');
}
