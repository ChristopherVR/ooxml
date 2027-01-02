import type { CfvoThreshold, ConditionalFormat, ConditionalRule, IconChoice } from './model';

/** SpreadsheetML icon sets in BIFF12 KPISets order. */
export const ICON_SETS: readonly string[] = [
	'3Arrows',
	'3ArrowsGray',
	'3Flags',
	'3TrafficLights1',
	'3TrafficLights2',
	'3Signs',
	'3Symbols',
	'3Symbols2',
	'4Arrows',
	'4ArrowsGray',
	'4RedToBlack',
	'4Rating',
	'4TrafficLights',
	'5Arrows',
	'5ArrowsGray',
	'5Rating',
	'5Quarters',
];

/** The sets Excel 2010 added: only its own namespace (`x14`) can name them (MS-XLSX 2.7.10). */
const X14_SETS: readonly unknown[] = ['3Stars', '3Triangles', '5Boxes'];
export const isX14IconSet = (set: string | undefined): boolean => X14_SETS.includes(set);

export const isIconSet = (set: unknown): set is string =>
	typeof set === 'string' && (ICON_SETS.includes(set) || isX14IconSet(set));

/** One icon per threshold, null for none: the rule of `x14:cfIcon`, also for what a peer sends. */
export const areIconChoices = (raw: unknown, count: number): raw is (IconChoice | null)[] =>
	Array.isArray(raw) &&
	raw.length === count &&
	raw.every(
		(icon: Partial<IconChoice> | null | undefined) =>
			icon === null ||
			(isIconSet(icon?.set) &&
				Number.isInteger(icon.index) &&
				icon.index! >= 0 &&
				icon.index! < Number(icon.set[0])),
	);

/** The id of an `x14` rule; one without an id goes by its number. */
export const isRuleId = (id: string): boolean => /^[-\d{}a-f]{1,40}$/i.test(id);

type IconRule = Extract<ConditionalRule, { type: 'iconSet' }>;

/** A rule with a set, icons or a formula that the plain rules of a sheet have no words for. */
export const hasX14Icons = (rule: IconRule): boolean =>
	isX14IconSet(rule.iconSet) || rule.icons !== undefined || rule.formula !== undefined;

/**
 * Whether a threshold is on another sheet. A `!` outside quotes says so, and it is in the error that
 * a deleted sheet leaves (`#REF!`) too: the extension can hold anything a plain rule can, so what is
 * not clear goes there.
 */
const isOnSheet = ({ value }: CfvoThreshold): boolean =>
	!!value?.includes('!') && value.replace(/"[^"]*"|'[^']*'/g, '').includes('!');

/** A rule of an older set that is in the `x14` extension for nothing but its thresholds. */
export const isSheetIconRule = (rule: ConditionalRule): rule is IconRule =>
	rule.type === 'iconSet' && !hasX14Icons(rule) && rule.thresholds.some(isOnSheet);

/** A rule only the `x14` extension of the sheet can hold. */
export const isX14IconRule = (rule: IconRule): boolean =>
	hasX14Icons(rule) || isSheetIconRule(rule);

/** Whether one of the conditional formats shows icons of a set. */
export const showsIconSet = (formats: readonly ConditionalFormat[], set: string): boolean =>
	formats.some(({ rules }) =>
		rules.some(
			(rule) =>
				rule.type === 'iconSet' &&
				(rule.icons ? rule.icons.some((icon) => icon?.set === set) : rule.iconSet === set),
		),
	);
