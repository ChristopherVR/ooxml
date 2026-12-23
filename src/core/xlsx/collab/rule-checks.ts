// What a conditional rule of a room has to be: every field that drawing, editing or saving it reads
// has its type, so one bad rule of a peer cannot stop a save. Fields of a later build pass.
import { NS, parseXml } from '../../xml/index';
import { areIconChoices, isIconSet } from '../conditional-icons';
import { TIME_PERIODS } from '../model';
import { isRecord } from './schema';
import {
	type Checks,
	every,
	isBool,
	isInt,
	isNum,
	isText,
	oneOf,
	optional,
	pass,
} from './setting-checks';

const shape =
	(checks: Checks) =>
	(raw: unknown): boolean =>
		isRecord(raw) && pass(raw, checks, 'any');

const isAmount = (v: unknown): boolean => isNum(v, -1e9);
const isShort = (v: unknown): boolean => isText(v, 255);
const isFormula = (v: unknown): boolean => isText(v, 8192);

const isColor = shape({
	rgb: isShort,
	theme: isAmount,
	tint: isAmount,
	indexed: isAmount,
	auto: isBool,
});
const isEdge = shape({ style: isShort, color: isColor });
const isFill = shape({
	pattern: isShort,
	fgColor: isColor,
	bgColor: isColor,
	stops: (v) => every(v, 256, shape({ position: isAmount, color: isColor })),
	degree: isAmount,
	left: isAmount,
	right: isAmount,
	top: isAmount,
	bottom: isAmount,
});
const isStyle = shape({
	font: shape({
		underline: isShort,
		vertAlign: isShort,
		size: isAmount,
		color: isColor,
		name: isShort,
		family: isAmount,
		scheme: isShort,
	}),
	numFmt: isText,
	fill: (v) => isFill(v) && isRecord(v) && (v.type !== 'gradient' || v.stops !== undefined),
	border: shape({
		left: isEdge,
		right: isEdge,
		top: isEdge,
		bottom: isEdge,
		diagonal: isEdge,
		diagonalUp: isBool,
		diagonalDown: isBool,
	}),
});

const isThreshold = (v: unknown): boolean =>
	isRecord(v) &&
	oneOf('min', 'max', 'num', 'percent', 'percentile', 'formula')(v.type) &&
	optional(v.value, isFormula);

/** The bar settings of Excel 2010, which each save parses. */
function isBarExtension(v: unknown): boolean {
	if (!isText(v, 65_536)) return false;
	try {
		const root = parseXml(v).documentElement;
		return root.localName === 'cfRule' && root.namespaceURI === NS.x14;
	} catch {
		return false;
	}
}

const FIELDS: Checks = {
	priority: (v) => isAmount(v) && Number.isInteger(v),
	stopIfTrue: isBool,
	// The number a PivotTable knows the rule by.
	pivot: (v) => isInt(v, 2 ** 31 - 1),
	operator: oneOf(
		'lessThan',
		'lessThanOrEqual',
		'equal',
		'notEqual',
		'greaterThanOrEqual',
		'greaterThan',
		'between',
		'notBetween',
	),
	formulas: (v) => every(v, 3, isFormula),
	formula: isFormula,
	style: isStyle,
	thresholds: (v) => every(v, 64, isThreshold),
	colors: (v) => every(v, 64, isColor),
	min: isThreshold,
	max: isThreshold,
	color: isColor,
	minLength: isAmount,
	maxLength: isAmount,
	extensionId: isShort,
	extensionXml: isBarExtension,
	iconSet: isIconSet,
	reverse: isBool,
	showValue: isBool,
	rank: isAmount,
	bottom: isBool,
	percent: isBool,
	below: isBool,
	equalAverage: isBool,
	stdDev: isAmount,
	text: isText,
	timePeriod: oneOf(...TIME_PERIODS),
};

const PLAIN = ['style'];
const TEXT = ['text', 'style'];
/** What each type of rule needs besides its priority. */
const NEEDS: Record<string, readonly string[]> = {
	cellIs: ['operator', 'formulas', 'style'],
	expression: ['formula', 'style'],
	colorScale: ['thresholds', 'colors'],
	dataBar: ['min', 'max', 'color'],
	iconSet: ['iconSet', 'thresholds'],
	top10: ['rank', 'style'],
	aboveAverage: PLAIN,
	duplicateValues: PLAIN,
	uniqueValues: PLAIN,
	containsBlanks: PLAIN,
	notContainsBlanks: PLAIN,
	containsErrors: PLAIN,
	notContainsErrors: PLAIN,
	containsText: TEXT,
	notContainsText: TEXT,
	beginsWith: TEXT,
	endsWith: TEXT,
	timePeriod: ['timePeriod', 'style'],
};

export function isConditionalRule(raw: unknown): boolean {
	if (!isRecord(raw) || typeof raw.type !== 'string' || !Object.hasOwn(NEEDS, raw.type))
		return false;
	if (![...NEEDS[raw.type]!, 'priority'].every((name) => raw[name] !== undefined)) return false;
	if (!pass(raw, FIELDS, 'any')) return false;
	if (raw.type !== 'iconSet') return true;
	// A threshold and, when the user chose them, an icon for each icon of the set.
	const count = Number((raw.iconSet as string)[0]);
	return (
		(raw.thresholds as unknown[]).length === count &&
		optional(raw.icons, (v) => areIconChoices(v, count))
	);
}
