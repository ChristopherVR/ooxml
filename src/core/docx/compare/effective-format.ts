import { overridesTableStyleFontSizeAndJustification } from '../compatibility';
import { documentBlockLists } from '../document-paragraphs';
import type { Block, DocumentModel, Paragraph, Table, TextRun } from '../model';
import { resolveTableStyleFormattingCached } from '../resolve-table';
import {
	DIRECT_RUN_PROPERTY_KEYS,
	resolveRunFormatting,
	type RunFormattingContext,
} from '../run-formatting';
import type { RunFormatting } from '../run-style-model';
import { tableColumnCount } from '../table-grid';

/**
 * The formatting a comparison sees of a run: its direct properties, except those that only spell
 * out the value already in force (Word's `w:color w:val="auto"` over automatic colour,
 * `w:spacing w:val="0"`, `w:highlight w:val="none"`, `w:b w:val="0"` over text that is not bold).
 * Such a property is the same formatting as no property, so two copies of one text that differ
 * only by it are not reformatted (#1098). A property that changes what is in force (`w:b
 * w:val="0"` under a bold style) is kept.
 */

type Key = (typeof DIRECT_RUN_PROPERTY_KEYS)[number];
type Values = Partial<Record<keyof RunFormatting, unknown>>;

/** Properties that resolve together: one of them set by the run decides them all. */
const GROUPS: readonly (readonly (keyof RunFormatting)[])[] = [
	['color', 'colorTheme'],
	['underline', 'underlineStyle', 'underlineColor', 'underlineColorTheme'],
	['shadingFill', 'shadingThemeFill'],
	[
		'fontFamily',
		'fontFamilyHAnsi',
		'fontFamilyEastAsia',
		'fontFamilyComplexScript',
		'fontHint',
		'fontTheme',
		'fontHAnsiTheme',
	],
];

/** What a property is when no level sets it (ECMA-376 17.3.2). */
const DEFAULTS: Values = {
	bold: false,
	italic: false,
	boldComplexScript: false,
	italicComplexScript: false,
	caps: false,
	smallCaps: false,
	strike: false,
	doubleStrike: false,
	outline: false,
	shadow: false,
	emboss: false,
	imprint: false,
	vanish: false,
	noProof: false,
	forceComplexScript: false,
	snapToGrid: true,
	highlight: 'none',
	verticalAlign: 'baseline',
	characterSpacingTwips: 0,
	kerningHalfPoints: 0,
	positionHalfPoints: 0,
	textScalePercent: 100,
	ligatures: 'none',
	numSpacing: 'default',
	numForm: 'default',
};

/** Properties the styles resolve; `w:rStyle`, `w:rtl` and the other languages compare as written. */
const UNRESOLVED: ReadonlySet<Key> = new Set(['style', 'rtl', 'eastAsiaLanguage', 'bidiLanguage']);

const groupOf = new Map<string, readonly (keyof RunFormatting)[]>();
for (const group of GROUPS) for (const key of group) groupOf.set(key, group);

/** One group's values as drawn: what no level sets takes its default, and hidden parts drop. */
function visible(formatting: RunFormatting, group: readonly (keyof RunFormatting)[]): string {
	const values: Values = {};
	for (const key of group) values[key] = formatting[key] ?? DEFAULTS[key];
	if (group[0] === 'color' && values.color === undefined && values.colorTheme === undefined)
		values.color = 'auto';
	// Without an underline its style and colour show nothing.
	if (group[0] === 'underline' && !values.underline) return 'false';
	return JSON.stringify(values);
}

const rawSignature = (run: TextRun): string =>
	JSON.stringify(DIRECT_RUN_PROPERTY_KEYS.map((key) => run[key] ?? null));

/** The run's direct formatting with every property that only restates what is in force dropped. */
export function effectiveFormatSignature(run: TextRun, context: RunFormattingContext): string {
	const inherited = resolveRunFormatting(
		run.style === undefined ? { text: '' } : { text: '', style: run.style },
		context,
	);
	const applied = resolveRunFormatting(run, context);
	const same = new Map<string, boolean>();
	const restates = (key: Key): boolean => {
		const group = groupOf.get(key) ?? [key as keyof RunFormatting];
		const id = group[0]!;
		let result = same.get(id);
		if (result === undefined) {
			result = visible(applied, group) === visible(inherited, group);
			same.set(id, result);
		}
		return result;
	};
	return JSON.stringify(
		DIRECT_RUN_PROPERTY_KEYS.map((key) => {
			const value = run[key];
			if (value === undefined) return null;
			return !UNRESOLVED.has(key) && restates(key) ? null : value;
		}),
	);
}

const SIGNATURE = Symbol('docx.compare.formatSignature');
interface Signed {
	[SIGNATURE]?: { raw: string; effective: string };
}

/**
 * The formatting of a run as compared. A run annotated by {@link annotateFormatSignatures} (or a
 * copy of one, which carries the annotation) whose properties are unchanged gives its effective
 * signature; any other run its direct properties as written.
 */
export function formatSignature(run: TextRun): string {
	const raw = rawSignature(run);
	const signed = (run as Signed)[SIGNATURE];
	return signed?.raw === raw ? signed.effective : raw;
}

/**
 * Records on every run of `model` (body, tables, headers and footers, notes and text boxes) the
 * signature its formatting has in that document's styles. The record is a symbol-keyed property:
 * spreading a run keeps it, saving and cloning do not.
 */
export function annotateFormatSignatures(model: DocumentModel): void {
	const base = {
		runCatalog: model.characterStyles,
		paragraphCatalog: model.paragraphStyles,
		overrideTableStyleFontSizeAndJustification: overridesTableStyleFontSizeAndJustification(model),
	};
	const seen = new WeakSet<object>();
	const paragraph = (block: Paragraph, tableStyleRun?: RunFormatting): void => {
		const context: RunFormattingContext = {
			...base,
			paragraphStyleId: block.style,
			...(tableStyleRun ? { tableStyleRun } : {}),
		};
		for (const run of block.runs) {
			if (seen.has(run)) continue;
			seen.add(run);
			(run as Signed)[SIGNATURE] = {
				raw: rawSignature(run),
				effective: effectiveFormatSignature(run, context),
			};
			const content = run.image?.textBoxContent;
			if (content) blocks(content.blocks);
		}
	};
	const table = (block: Table): void => {
		const rowCount = block.rows.length;
		const columnCount = tableColumnCount(block);
		block.rows.forEach((row, rowIndex) => {
			let column = block.rowProperties?.[rowIndex]?.gridBefore ?? 0;
			for (const cell of row) {
				const tableStyleRun = block.style
					? resolveTableStyleFormattingCached(
							block.style,
							model.tableStyles,
							block.look,
							rowIndex,
							rowCount,
							column,
							columnCount,
						).run
					: undefined;
				for (const item of cell.paragraphs) paragraph(item, tableStyleRun);
				for (const item of cell.sourceBlocks ?? [])
					if (item.type === 'paragraph') paragraph(item, tableStyleRun);
					else table(item);
				column += cell.gridSpan ?? 1;
			}
		});
	};
	const blocks = (list: readonly Block[]): void => {
		for (const block of list)
			if (block.type === 'paragraph') paragraph(block);
			else table(block);
	};
	for (const list of documentBlockLists(model)) blocks(list);
}
