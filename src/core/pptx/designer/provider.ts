/**
 * Plans from a host's own provider. They come from outside, so they are read field by field: only
 * the known fields, finite numbers, theme colours and the slide's own elements pass. The build step
 * then holds them to the same rules as the built-in ideas.
 *
 * @module pptx/designer/provider
 */
import { isThemeColorSchemeName } from '../core/color/theme-color-ref';
import type { PptxThemeColorRef } from '../core/types';
import type { DesignBox, DesignDecoration, DesignPlacement, DesignPlan } from './types';

/** Most plans read from one answer, and most coloured areas in one plan. */
export const MAX_PROVIDER_PLANS = 40;
const MAX_DECORATIONS = 12;
const MAX_PLACEMENTS = 10;

const SHAPES = ['rect', 'roundRect', 'ellipse'] as const;
const ALIGNMENTS = ['top', 'middle', 'bottom'] as const;
const FRACTIONS = ['lumMod', 'lumOff', 'tint', 'shade'] as const;

type Fields = Record<string, unknown>;

const fieldsOf = (value: unknown): Fields | undefined =>
	typeof value === 'object' && value !== null && !Array.isArray(value)
		? (value as Fields)
		: undefined;

const isId = (value: unknown): value is string =>
	typeof value === 'string' && value.length > 0 && value.length <= 500;

function readBox(fields: Fields): DesignBox | undefined {
	const { x, y, width, height } = fields;
	const isNumber = (value: unknown): value is number => Number.isFinite(value);
	return isNumber(x) && isNumber(y) && isNumber(width) && isNumber(height)
		? { x, y, width, height }
		: undefined;
}

/** Read every item, or `undefined` when one is not valid or there are too many. */
function readAll<T>(value: unknown, most: number, read: (item: unknown) => T | undefined) {
	if (!Array.isArray(value) || value.length > most) return undefined;
	const items: T[] = [];
	for (const item of value) {
		const result = read(item);
		if (result === undefined) return undefined;
		items.push(result);
	}
	return items;
}

function readPlacement(value: unknown): DesignPlacement | undefined {
	const fields = fieldsOf(value);
	const box = fields && readBox(fields);
	if (!fields || !box || !isId(fields.elementId)) return undefined;
	const verticalAlign = ALIGNMENTS.find((name) => name === fields.verticalAlign);
	const columns = [2, 3].find((count) => count === fields.columns);
	return {
		elementId: fields.elementId,
		...box,
		...(fields.isCropped === true && { isCropped: true }),
		...(fields.isBehind === true && { isBehind: true }),
		...(columns && { columns }),
		...(verticalAlign && { verticalAlign }),
	};
}

function readColor(value: unknown): PptxThemeColorRef | undefined {
	const fields = fieldsOf(value);
	const scheme = fields?.scheme;
	// `phClr` only has a meaning inside a theme's style matrix.
	if (!fields || !isThemeColorSchemeName(scheme) || scheme === 'phClr') return undefined;
	const color: PptxThemeColorRef = { scheme };
	for (const name of FRACTIONS) {
		const fraction = fields[name];
		if (fraction === undefined) continue;
		if (typeof fraction !== 'number' || !(fraction >= 0 && fraction <= 1)) return undefined;
		color[name] = fraction;
	}
	return color;
}

function readDecoration(value: unknown): DesignDecoration | undefined {
	const fields = fieldsOf(value);
	const box = fields && readBox(fields);
	const shape = SHAPES.find((name) => name === fields?.shape);
	const fill = readColor(fields?.fill);
	return box && shape && fill ? { shape, ...box, fill } : undefined;
}

function readPlan(value: unknown, index: number): DesignPlan | undefined {
	const fields = fieldsOf(value);
	if (!fields) return undefined;
	const place = readAll(fields.place, MAX_PLACEMENTS, readPlacement);
	const decorate =
		fields.decorate === undefined ? [] : readAll(fields.decorate, MAX_DECORATIONS, readDecoration);
	if (!place || !decorate) return undefined;
	const diagram = fieldsOf(fields.smartArt);
	if (fields.smartArt !== undefined && !(isId(diagram?.elementId) && isId(diagram.layoutId))) {
		return undefined;
	}
	return {
		family: 'provider',
		variant: String(index + 1),
		place,
		decorate,
		...(isId(diagram?.elementId) &&
			isId(diagram.layoutId) && {
				smartArt: { elementId: diagram.elementId, layoutId: diagram.layoutId },
			}),
	};
}

/** The valid plans in a provider's answer. An invalid one is left out; it never stops the others. */
export function readDesignPlans(answer: unknown): DesignPlan[] {
	if (!Array.isArray(answer)) return [];
	return answer
		.slice(0, MAX_PROVIDER_PLANS)
		.map(readPlan)
		.filter((plan) => plan !== undefined);
}
