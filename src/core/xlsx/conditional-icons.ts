import type { ConditionalFormat } from './model';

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

/** Whether a conditional format of the model shows a set. Custom sets are kept, but not read. */
export const showsIconSet = (
	sheet: { conditionalFormats: readonly ConditionalFormat[] } | undefined,
	set: string,
): boolean =>
	!!sheet?.conditionalFormats.some(({ rules }) =>
		rules.some((rule) => rule.type === 'iconSet' && rule.iconSet === set),
	);
