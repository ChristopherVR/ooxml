import type { MergeOverlapStep } from 'ooxml-core/embedding';

/**
 * The texts of the save conflict dialog. `{provider}` is the storage's name, `{file}` the document's;
 * `{n}`, `{total}` and `{reason}` are filled in too. Sides, commands and the bulk choice use the
 * words of Office's own "Resolve conflicts" screens where Microsoft documents them.
 */
export const ui = {
	/** The storage's name when it has none: it stands where `{provider}` does. */
	storage: 'cloud storage',
	title: 'Resolve conflicts',
	introOverlaps:
		'Some of your changes in {file} conflict with changes by others. Your other changes are combined with theirs when you save.',
	introWhole: 'Your changes in {file} could not be combined with the newer version in {provider}.',
	keptOpen:
		'Nothing has been saved to {provider} yet. Your changes are still in the open document.',
	keptDevice: 'Nothing has been saved to {provider} yet. Your changes are kept on this device.',
	formatChanged:
		'The file in {provider} now has a different format. Save a copy to keep your changes.',
	choose: 'Choose for each change',
	chooseHint: 'See both versions of every conflicting change and pick one.',
	copy: 'Save a copy',
	copyHint: 'Saves your version as a new file and leaves the file in {provider} as it is.',
	latest: 'Discard my changes and open the latest version',
	latestHintDownload: 'Your version is downloaded first, so nothing is lost.',
	latestHintLibrary: 'Your version is kept as a separate file in your library.',
	downloads: 'Download',
	downloadMine: 'My version',
	downloadLatest: 'Latest version',
	downloadAll: 'All versions (.zip)',
	cancel: 'Keep editing',
	archiveFailed: 'The versions could not be put into one file. Download them one at a time.',
	downloadFailed: 'The download could not be started.',
	copyFailed: 'The copy could not be saved.',
	latestFailed: 'The latest version could not be opened. Your changes are still in the document.',
	inspect: 'Details',
	loading: 'Loading...',
	why: 'Why the changes were not combined:',
	changedRemote: 'Changed in {provider} since you opened the file:',
	changedLocal: 'Changed by you:',
	changedBoth: 'Changed in both:',
	sameContent: 'The newer version has the same content as the one you opened.',
	compareFailed: 'The versions could not be compared.',
	partChanged: '{name} (changed)',
	partAdded: '{name} (added)',
	partRemoved: '{name} (removed)',
	issueKeepsChanging: 'The file kept changing while your changes were being saved.',
	issueFailed: 'Combining the versions failed.',
	issueFormat: 'The file changed to another format.',
	issueNoMerger: 'Files of this kind cannot be combined here.',
	note: 'Pick a version for each conflict. The version you pick is used there as a whole; all other changes of both versions are kept.',
	again:
		'The file in {provider} has changed again. Your choices for conflicts that stayed the same are still selected.',
	failed:
		'Your choices could not be combined safely. Nothing was saved to {provider}. Choose a whole version instead.',
	more: 'These changes also need a choice before anything is saved.',
	saveFailed: 'The save failed. Your choices are kept, so you can try again.',
	editedMeanwhile:
		'You edited the document after this save started. Save again before you discard your changes.',
	restMine: 'Use my changes for the remaining conflicts',
	restTheirs: 'Use changes by others for the remaining conflicts',
	clear: 'Clear choices',
	next: 'Next conflict to resolve',
	apply: 'Apply and save',
	back: 'Back',
	progress: '{n} of {total} resolved',
	before: 'Before',
	mine: 'My changes',
	theirs: 'Changes by others',
	edited: 'Both versions changed this.',
	added: 'Both versions added something here.',
	removedMine: 'You removed this; the other version changed it.',
	removedTheirs: 'The other version removed this; you changed it.',
	nothing: 'Not there',
	noText: 'No text',
	object: '[object]',
	details: 'Differences in formatting and properties',
	truncated: 'Not everything is shown.',
	shown: 'Changes by others were combined with yours and are now shown.',
	notShown:
		'Your changes were saved together with changes by others. Save again to show those here.',
	close: 'Close',
	separator: ', ',
} as const;

/** A place in the document: its bare name, with a number, and as a run from one number to another. */
export type PlaceForms = readonly [bare: string, one: string, run: string];
export type PlaceStrings = Readonly<Record<MergeOverlapStep['kind'], string | PlaceForms>>;

export const places: PlaceStrings = {
	paragraph: ['Paragraph', 'Paragraph {n}', 'Paragraphs {n} to {to}'],
	section: ['Section', 'Section {n}', 'Sections {n} to {to}'],
	style: 'Style',
	table: ['Table', 'Table {n}', 'Tables {n} to {to}'],
	row: ['Row', 'Row {n}', 'Rows {n} to {to}'],
	column: ['Column', 'Column {n}', 'Columns {n} to {to}'],
	header: ['Header', 'Header {n}', 'Headers {n} to {to}'],
	footer: ['Footer', 'Footer {n}', 'Footers {n} to {to}'],
	footnote: ['Footnote', 'Footnote {n}', 'Footnotes {n} to {to}'],
	endnote: ['Endnote', 'Endnote {n}', 'Endnotes {n} to {to}'],
	comment: ['Comment', 'Comment {n}', 'Comments {n} to {to}'],
	slide: ['Slide', 'Slide {n}', 'Slides {n} to {to}'],
	notes: ['Notes', 'Notes of slide {n}', 'Notes of slides {n} to {to}'],
	layout: ['Slide layout', 'Slide layout {n}', 'Slide layouts {n} to {to}'],
	master: ['Slide master', 'Slide master {n}', 'Slide masters {n} to {to}'],
	page: ['Page', 'Page {n}', 'Pages {n} to {to}'],
	shape: ['Shape', 'Shape {n}', 'Shapes {n} to {to}'],
	sheet: ['Sheet', 'Sheet {n}', 'Sheets {n} to {to}'],
	cell: 'Cell',
	note: ['Note', 'Note {n}', 'Notes {n} to {to}'],
	text: 'Text',
	position: 'Position and size',
	format: 'Formatting',
	cells: 'Cells',
	rows: ['Rows', 'Row {n}', 'Rows {n} to {to}'],
	columns: ['Columns', 'Column {n}', 'Columns {n} to {to}'],
	filter: 'Filter',
	validation: 'Data validation',
	conditionalFormatting: 'Conditional formatting',
	definedName: 'Name',
	thread: ['Comment thread', 'Comment thread {n}', 'Comment threads {n} to {to}'],
	connection: ['Connection', 'Connection {n}', 'Connections {n} to {to}'],
	data: 'Data',
	chart: ['Chart', 'Chart {n}', 'Charts {n} to {to}'],
	smartArt: ['SmartArt graphic', 'SmartArt graphic {n}', 'SmartArt graphics {n} to {to}'],
	picture: ['Picture', 'Picture {n}', 'Pictures {n} to {to}'],
	object: ['Object', 'Object {n}', 'Objects {n} to {to}'],
	macros: 'Macros',
	ribbon: 'Custom ribbon',
	settings: 'Settings',
	document: 'Whole document',
};

/**
 * The names a place can have that are terms of the application, not text of the document: what a
 * merger calls a workbook setting, a kind of object, or a document property. Any other name is
 * shown as it is. The keys include the `WORKBOOK_PLACE_NAMES` of `ooxml-core/xlsx/collab`.
 */
export const terms = {
	'page setup': 'Page setup',
	'page breaks': 'Page breaks',
	protection: 'Protection',
	visibility: 'Visibility',
	'tab color': 'Tab color',
	'default size': 'Default row height and column width',
	view: 'View',
	'custom views': 'Custom views',
	scenarios: 'Scenarios',
	'data tables': 'Data tables',
	calculation: 'Calculation',
	'date system': 'Date system',
	theme: 'Theme',
	colors: 'Colors',
	title: 'Title',
	subject: 'Subject',
	author: 'Author',
	tags: 'Tags',
	comments: 'Comments',
	category: 'Category',
	status: 'Status',
	language: 'Language',
	company: 'Company',
	manager: 'Manager',
	'hyperlink base': 'Hyperlink base',
	'custom properties': 'Custom properties',
	name: 'Name',
	'sheet order': 'Sheet order',
	link: 'Hyperlink',
	Slicers: 'Slicers',
	PivotTables: 'PivotTables',
	Sparklines: 'Sparklines',
	properties: 'Properties',
	fonts: 'Fonts',
	lists: 'Lists',
	'table styles': 'Table styles',
	'slide size and order': 'Slide size and order',
	animations: 'Animations',
	transition: 'Transition',
	background: 'Background',
} as const;

export type TermStrings = Readonly<Record<keyof typeof terms, string>>;
export type ConflictUiStrings = Readonly<Record<keyof typeof ui, string>>;
export interface ConflictStrings {
	readonly ui: ConflictUiStrings;
	readonly places: PlaceStrings;
	readonly terms: TermStrings;
}
