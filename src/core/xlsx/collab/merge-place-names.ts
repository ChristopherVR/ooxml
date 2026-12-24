// The names that say what a choice of a workbook merge is about, where its place has no name of the
// document itself. A dialog translates them by their exact text.

/** The setting that an entry of a sheet or of the workbook belongs to, by the name of the entry. */
const SETTINGS = {
	pageSetup: 'page setup',
	printOptions: 'page setup',
	'source:pageMargins': 'page setup',
	'source:pageSetup': 'page setup',
	'source:headerFooter': 'page setup',
	rowBreaks: 'page breaks',
	colBreaks: 'page breaks',
	protection: 'protection',
	'source:sheetProtection': 'protection',
	protectedRanges: 'protection',
	state: 'visibility',
	tabColor: 'tab color',
	'source:sheetPr': 'tab color',
	defaultRowHeight: 'default size',
	defaultColWidth: 'default size',
	format: 'default size',
	'source:sheetFormatPr': 'default size',
	view: 'view',
	customViews: 'custom views',
	scenarios: 'scenarios',
	dataTables: 'data tables',
	structureLocked: 'protection',
	workbookPasswordHash: 'protection',
	workbookModernHash: 'protection',
	'xml:workbookProtection': 'protection',
	calcMode: 'calculation',
	iterate: 'calculation',
	'xml:calcPr': 'calculation',
	date1904: 'date system',
	theme: 'theme',
	'styles:colors': 'colors',
} as const;

/** The same for the document properties; others are only `properties`. */
const PROPERTIES = {
	title: 'title',
	subject: 'subject',
	creator: 'author',
	keywords: 'tags',
	description: 'comments',
	category: 'category',
	contentStatus: 'status',
	language: 'language',
	company: 'company',
	manager: 'manager',
	hyperlinkBase: 'hyperlink base',
	custom: 'custom properties',
} as const;

/** What a choice can be about apart from settings. */
export const PLACE = {
	name: 'name',
	order: 'sheet order',
	pageSetup: 'page setup',
	link: 'link',
	slicers: 'Slicers',
	pivots: 'PivotTables',
	sparklines: 'Sparklines',
	properties: 'properties',
} as const;

export type WorkbookPlaceName =
	| (typeof SETTINGS)[keyof typeof SETTINGS]
	| (typeof PROPERTIES)[keyof typeof PROPERTIES]
	| (typeof PLACE)[keyof typeof PLACE];

/** Every such name. Any other name in a place is one of the document: a sheet, a table, a style. */
export const WORKBOOK_PLACE_NAMES: readonly WorkbookPlaceName[] = [
	...new Set(
		[SETTINGS, PROPERTIES, PLACE].flatMap((names): WorkbookPlaceName[] => Object.values(names)),
	),
];

const own = <T extends object>(names: T, key: string): T[keyof T] | undefined =>
	Object.hasOwn(names, key) ? names[key as keyof T] : undefined;

export const settingName = (entry: string): WorkbookPlaceName | undefined => own(SETTINGS, entry);
export const propertyName = (property: string): WorkbookPlaceName =>
	own(PROPERTIES, property) ?? PLACE.properties;
