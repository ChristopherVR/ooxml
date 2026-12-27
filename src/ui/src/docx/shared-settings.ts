// The theme, the styles, the mail merge and the page setup that a co-author's editor puts in the
// attributes of a shared document. Each value that a save would refuse, or write as something no
// file may hold, is left out: what the document had there before stays. Loaded with the
// collaboration code only.
import {
	createDocument,
	isWritableSectionField,
	validateDocumentModel,
	wordThemeXml,
	type Block,
	type DocumentModel,
	type Paragraph,
	type SectionProperties,
	type NumberingCatalog,
	type StyleCatalogs,
	type Table,
} from 'ooxml-core/docx';
import { checkedBlocks, leftOut } from 'ooxml-core/docx/ui';
import { THEME_COLOR_SLOTS } from 'ooxml-core/drawingml';

type Fields = Record<string, unknown>;
type Test = (value: unknown) => boolean;

const isObject = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !Array.isArray(value);
const isText: Test = (value) => typeof value === 'string' && value.length <= 1024;
const isFlag: Test = (value) => typeof value === 'boolean';
const isColorSlot: Test = (value) => (THEME_COLOR_SLOTS as readonly unknown[]).includes(value);
const isCount: Test = (value) => Number.isInteger(value) && Number(value) >= 0;

/** `value` with the fields that do not pass their test as `prior` has them. */
function sound(value: Fields, prior: Fields | undefined, tests: Record<string, Test>): Fields {
	const wrong = Object.keys(value).filter(
		(key) => value[key] !== undefined && Object.hasOwn(tests, key) && !tests[key]!(value[key]),
	);
	return instead(value, prior, wrong);
}

/** `value` with the fields `wrong` as `prior` has them. */
function instead(value: Fields, prior: Fields | undefined, wrong: readonly string[]): Fields {
	if (!wrong.length) return value;
	leftOut.count++;
	const kept = { ...value };
	for (const key of wrong)
		if (prior?.[key] === undefined) delete kept[key];
		else kept[key] = prior[key];
	return kept;
}

/** `value` with each of its fields as `read` leaves it; the same object when that changes none. */
function mapped(value: Fields, read: (field: unknown, key: string) => unknown): Fields {
	let kept = value;
	for (const [key, field] of Object.entries(value)) {
		const next = read(field, key);
		if (next === field) continue;
		if (kept === value) kept = { ...value };
		if (next === undefined) delete kept[key];
		else kept[key] = next;
	}
	return kept;
}

/** Whether everything in `value` is text. */
const textsOnly: Test = (value) => isObject(value) && Object.values(value).every(isText);

type Theme = NonNullable<DocumentModel['theme']>;
const FACES = { latin: isText, eastAsia: isText, complexScript: isText, scripts: textsOnly };
/** Where markup names another part of the package. */
const REFERENCES = /\br:(?:embed|link|id|pict)\s*=\s*\\?["']([^"'\\]*)/g;

/** Whether each part that the fills and effects of a theme name comes with them. */
function hasItsMedia(scheme: Theme['formatScheme']): boolean {
	const named = [...(JSON.stringify(scheme) ?? '').matchAll(REFERENCES)].map(([, id]) => id!);
	if (!named.length) return true;
	const pictures = [...scheme!.fillStyles, ...scheme!.backgroundFillStyles];
	return named.every((id) =>
		pictures.some(({ fill, media }) => media && fill.kind === 'picture' && fill.relId === id),
	);
}

function soundTheme(value: unknown, prior: Theme | undefined): Theme | undefined {
	if (!isObject(value)) {
		// A document keeps its theme: Word has no command that takes it away.
		if (prior) leftOut.count++;
		return prior;
	}
	const before = prior as Fields | undefined;
	const usual = { colors: {}, colorMapping: {}, fonts: { major: {}, minor: {} } };
	let theme = sound({ ...value }, before ?? usual, {
		...{ name: isText, colorSchemeName: isText, fontSchemeName: isText, fontScripts: textsOnly },
		...{ colors: isObject, colorMapping: isObject },
		fonts: (fonts) => isObject(fonts) && isObject(fonts.major) && isObject(fonts.minor),
	});
	const missing = Object.keys(usual).filter((key) => theme[key] === undefined);
	theme = instead(theme, before ?? usual, missing);
	const was = (key: string) => before?.[key] as Fields | undefined;
	const colors = theme.colors as Fields;
	theme.colors = instead(
		colors,
		was('colors'),
		Object.keys(colors).filter(
			(slot) => !isColorSlot(slot) || !/^#?[0-9a-f]{6}$/i.test(String(colors[slot])),
		),
	);
	const mapping = theme.colorMapping as Fields;
	theme.colorMapping = instead(
		mapping,
		was('colorMapping'),
		Object.keys(mapping).filter(
			(name) => !/^(?:bg|tx)[12]$/.test(name) || !isColorSlot(mapping[name]),
		),
	);
	theme.fonts = mapped(theme.fonts as Fields, (faces, role) =>
		sound(faces as Fields, was('fonts')?.[role] as Fields | undefined, FACES),
	);
	const scheme = theme.formatScheme as Theme['formatScheme'];
	const same = JSON.stringify(scheme) === JSON.stringify(prior?.formatScheme);
	try {
		if (!same && !hasItsMedia(scheme)) throw new Error('A part of the theme is missing.');
		wordThemeXml(theme as unknown as Theme);
	} catch {
		theme = instead(theme, before, ['formatScheme']);
	}
	return JSON.stringify(theme) === JSON.stringify(value)
		? (value as unknown as Theme)
		: (theme as unknown as Theme);
}

/** What the check of the body leaves of formatting: styles hold it in the same fields. */
function formatting(
	value: unknown,
	wrap: (fields: Fields) => Block,
	unwrap: (block: Block) => unknown,
) {
	if (value === undefined) return value;
	if (!isObject(value)) {
		leftOut.count++;
		return {};
	}
	const block = wrap(value);
	const [checked] = checkedBlocks([block]);
	if (checked === block) return value;
	const kept = unwrap(checked!) as Fields;
	return Object.fromEntries(
		Object.keys(value)
			.filter((key) => kept[key] !== undefined)
			.map((key) => [key, kept[key]]),
	);
}
const blockOf = (block: object) => block as unknown as Block;
const run = (value: unknown) =>
	formatting(
		value,
		(fields) => blockOf({ type: 'paragraph', id: '', runs: [{ ...fields, text: '' }] }),
		(block) => (block as Paragraph).runs[0],
	);
const paragraph = (value: unknown) =>
	formatting(
		value,
		(fields) => blockOf({ ...fields, type: 'paragraph', id: '', runs: [] }),
		(block) => block,
	);
const tableLook = (value: unknown) =>
	formatting(
		value,
		(fields) => blockOf({ ...fields, type: 'table', id: '', rows: [] }),
		(block) => block,
	);
const cellLook = (value: unknown) =>
	formatting(
		value,
		(fields) => blockOf({ type: 'table', id: '', rows: [[{ ...fields, paragraphs: [] }]] }),
		(block) => (block as Table).rows[0]![0],
	);

const isNumbering: Test = (value) =>
	isObject(value) && isCount(value.numId) && (value.level === undefined || isCount(value.level));
const STYLE: Record<string, Test> = {
	...{ name: isText, basedOn: isText, next: isText, linkedStyle: isText, aliases: isText },
	...{ eastAsiaLanguage: isText, bidiLanguage: isText, uiPriority: Number.isInteger },
	...{ isDefault: isFlag, customStyle: isFlag, quickFormat: isFlag, hidden: isFlag },
	...{ semiHidden: isFlag, unhideWhenUsed: isFlag, locked: isFlag },
	...{ numbering: isNumbering, rowBandSize: isCount, colBandSize: isCount },
	...{ indentTwips: Number.isInteger, conditional: isObject },
	type: (value) => value === 'character' || value === 'paragraph',
};
const TABLE_FIELDS = ['borders', 'cellMargins'];
const CELL_FIELDS = [
	...['shadingFill', 'percentageShading', 'shadingThemeFill', 'verticalAlign', 'margins'],
	'cellBorders',
];

/** The borders, margins and shading of a table style or of one region of it. */
function look(style: Fields): Fields {
	const only = (names: readonly string[]) =>
		Object.fromEntries(names.flatMap((name) => (name in style ? [[name, style[name]]] : [])));
	const { cellBorders, ...cell } = only(CELL_FIELDS);
	const given = { ...cell, ...(cellBorders !== undefined && { borders: cellBorders }) };
	const { borders, ...kept } = cellLook(given) as Fields;
	const read: Fields = {
		...(tableLook(only(TABLE_FIELDS)) as Fields),
		...kept,
		...(borders !== undefined && { cellBorders: borders }),
	};
	return mapped(style, (field, key) =>
		TABLE_FIELDS.includes(key) || CELL_FIELDS.includes(key) ? read[key] : field,
	);
}

function soundStyle(style: Fields, prior: Fields | undefined, kind: string): Fields {
	const kept = sound(style, prior, STYLE);
	if (kind !== 'tableStyles')
		return mapped({ formatting: {}, ...kept }, (field, key) =>
			key === 'formatting' ? (kind === 'paragraphStyles' ? paragraph : run)(field) : field,
		);
	return mapped(look(kept), (field, key) => {
		if (key === 'paragraphFormatting') return paragraph(field);
		if (key === 'runFormatting') return run(field);
		if (key !== 'conditional') return field;
		return mapped(field as Fields, (region) =>
			isObject(region)
				? mapped(look(region), (part, name) =>
						name === 'run' ? run(part) : name === 'paragraph' ? paragraph(part) : part,
					)
				: undefined,
		);
	});
}

function soundCatalog(value: unknown, prior: Fields | undefined, kind: string): unknown {
	if (value === undefined) return undefined;
	if (!isObject(value) || !isObject(value.styles)) {
		leftOut.count++;
		return prior;
	}
	const had = prior?.styles as Fields | undefined;
	const usual = kind === 'tableStyles' ? {} : { docDefaults: prior?.docDefaults ?? {} };
	return mapped({ warnings: [], ...usual, ...value }, (field, key) => {
		if (key === 'docDefaults') return (kind === 'paragraphStyles' ? paragraph : run)(field);
		if (key === 'warnings' || key === 'reservedStyleIds')
			return Array.isArray(field) && field.every(isText) ? field : [];
		if (/Language$/.test(key)) return isText(field) ? field : undefined;
		if (key !== 'styles') return field;
		return mapped(field as Fields, (style, id) => {
			// Nothing of a style that did not change needs another look.
			if (style === had?.[id]) return style;
			if (isObject(style) && style.id === id)
				return soundStyle(style, had?.[id] as Fields | undefined, kind);
			leftOut.count++;
			return had?.[id];
		});
	});
}

/** Whether each level of `lists` says how its number looks. */
const haveNumbers = ({ abstractNums }: NumberingCatalog): boolean =>
	Object.values(abstractNums).every(({ levels }) =>
		Object.values(levels).every(
			(level) => typeof level.lvlText === 'string' && typeof level.numFmt === 'string',
		),
	);

/** Whether the lists that come with styles are ones a save writes and the page shows. */
function areLists(value: unknown): boolean {
	try {
		const model = { ...createDocument(), numberingCatalog: value } as DocumentModel;
		return (
			isObject(value) &&
			!validateDocumentModel(model).length &&
			haveNumbers(value as unknown as NumberingCatalog)
		);
	} catch {
		return false;
	}
}

function soundStyles(value: unknown, prior: StyleCatalogs): unknown {
	if (value === null || value === undefined) return value;
	if (!isObject(value)) {
		leftOut.count++;
		return prior;
	}
	return mapped(value, (field, key) => {
		if (/^(?:paragraph|character|table)Styles$/.test(key))
			return soundCatalog(field, (prior as Fields)[key] as Fields | undefined, key);
		if (key !== 'numberingToInstall' || areLists(field)) return field;
		leftOut.count++;
		return undefined;
	});
}

const isSource: Test = textsOnly;
const MERGE: Record<string, Test> = {
	mainDocumentType: (value) =>
		/^(?:catalog|envelopes|mailingLabels|formLetters|email|fax)$/.test(String(value)),
	...{ dataType: isText, query: (value) => typeof value === 'string' },
	...{ dataSource: isSource, odsoSource: isSource, fieldMappings: Array.isArray },
};

function soundMerge(value: unknown, prior: DocumentModel['mailMerge']): unknown {
	if (value === null || value === undefined) return value;
	if (!isObject(value)) {
		leftOut.count++;
		return prior ?? null;
	}
	const kept = sound(value, prior as Fields | undefined, MERGE);
	const field = { type: isText, name: isText, mappedName: isText, column: isCount };
	return mapped(kept, (list, key) => {
		if (key !== 'fieldMappings') return list;
		const maps = list as unknown[];
		// The place in the list says which field of Word it is: a wrong one stays, empty.
		const read = maps.map((map) => sound(isObject(map) ? map : {}, undefined, field));
		return read.every((map, index) => map === maps[index]) ? list : read;
	});
}

const READERS: Record<string, (value: unknown, prior: DocumentModel) => unknown> = {
	documentTheme: (value, { theme }) => soundTheme(value, theme) ?? null,
	styleCatalogs: soundStyles,
	mailMerge: (value, { mailMerge }) => soundMerge(value, mailMerge),
};
const known = new Map(Object.keys(READERS).map((key) => [key, new WeakMap<object, unknown>()]));

/** `attrs` of a shared document with the theme, styles and mail merge that a save can write. */
export function soundSettings<T extends Fields>(attrs: T, prior: DocumentModel): T {
	return mapped(attrs, (value, key) => {
		const read = Object.hasOwn(READERS, key) ? READERS[key] : undefined;
		if (!read) return value;
		if (typeof value !== 'object' || value === null) return read(value, prior) ?? null;
		// Read once: these attributes seldom change.
		const before = known.get(key)!;
		if (!before.has(value)) {
			const result = read(value, prior) ?? null;
			before.set(value, result);
			if (typeof result === 'object' && result !== null) before.set(result, result);
		}
		return before.get(value);
	}) as T;
}

/**
 * The page setup of a shared document as a save takes it. A document has at least one section, a
 * break ends at a paragraph, and a setting the writer cannot change is the one the file has.
 */
export function soundSections(
	sections: SectionProperties[],
	prior: SectionProperties[] | undefined,
	blocks: readonly Block[],
): SectionProperties[] | undefined {
	if (!sections.length) {
		leftOut.count++;
		return prior;
	}
	const tables = new Set(blocks.flatMap(({ type, id }) => (type === 'table' ? [id] : [])));
	const kept = sections.filter(
		({ endsAtBlockId }, index) => index === sections.length - 1 || !tables.has(endsAtBlockId),
	);
	if (kept.length < sections.length) leftOut.count++;
	return kept.map((section, index) => {
		const before = (
			index === kept.length - 1
				? prior?.at(-1)
				: prior?.find(({ endsAtBlockId }) => endsAtBlockId === section.endsAtBlockId)
		) as Fields | undefined;
		const fields = { ...before, ...section } as Fields;
		const wrong = Object.keys(fields).filter(
			(key) =>
				!isWritableSectionField(key) &&
				JSON.stringify((section as unknown as Fields)[key]) !== JSON.stringify(before?.[key]),
		);
		return instead(section as unknown as Fields, before, wrong) as unknown as SectionProperties;
	});
}
