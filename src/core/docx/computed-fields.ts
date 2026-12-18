// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The fields whose results this package computes from the document itself: DOCPROPERTY, the
// AUTONUM fields, LISTNUM and SYMBOL. Layout draws these results, Update Fields writes them into the editor and a
// save writes them back as the fields' cached results, so all three read them from here.
import {
	AUTO_NUMBER_FIELDS,
	autoNumberResult,
	autoNumberStates,
	type AutoNumberState,
} from './auto-number-fields';
import {
	DOC_INFO_FIELD_MAP,
	NO_PROPERTY_NAME,
	UNKNOWN_PROPERTY,
	docInfoFieldResult,
	docPropertyResult,
	fieldProperties,
} from './doc-property-field';
import { compareFieldResult, ifFieldResult, quoteFieldResult } from './conditional-field';
import { documentParagraphs } from './cell-blocks';
import { documentBlockLists } from './document-paragraphs';
import { fieldTokens } from './field-instruction';
import { pageReference, relativePageReferenceKey } from './page-reference-field';
import { textBoxBookmarks } from './text-box-bookmarks';
import {
	DOLLAR_TEXT_RANGE_ERROR,
	ZERO_DIVIDE_ERROR,
	formulaFieldResult,
	isUndefinedBookmarkError,
	type NumberPictureFormat,
} from './formula-field';
import type { FormulaReferences } from './formula-table';
import type { ListNumberFields } from './list-number-fields';
import { computeListNumbering } from './numbering-format';
import { symbolFieldResult } from './symbol-field';
import { STATISTIC_FIELD_NAMES, statisticFieldResult } from './statistic-fields';
import { fieldName } from './field-runs';
import { sequenceFieldResults } from './sequence-fields';
import { withFieldResults, type FieldResultSpan } from './field-result-spans';
import { withStoryBlocks } from './field-stories';
import {
	PAGE_FIELD_NAMES,
	pageFieldResult,
	sourceOffset,
	type FieldPageLookup,
} from './page-field-result';

export type { FieldPageLookup } from './page-field-result';
import { dateFieldResult, type ClockFieldDefaults } from './field-date';
import { fieldResultLanguage } from './run-language';
import { docVariableResult } from './document-variables';
import type { DocumentPropertySet } from '../opc/properties/types';
import type { Block, DocumentModel, Paragraph } from './model';

/** What Word draws, in bold, for AUTONUM, AUTONUMLGL and AUTONUMOUT outside the main document. */
export const MAIN_DOCUMENT_ONLY = 'Main Document Only.';

/** What a computed field shows, and the font it draws in when that is not the run's own. */
export interface ComputedFieldResult {
	text: string;
	/** `\* CHARFORMAT`: formatted like the first letter of the field name. */
	charFormat?: boolean;
	fontFamily?: string;
	fontSizePt?: number;
	/** Some explicit field updates write Word's errors in bold. */
	bold?: true;
	/** A SYMBOL with the \h switch draws without changing its line spacing. */
	keepLineSpacing?: true;
	/** Word inverts bold on the result of a broken cross-reference. */
	toggleBold?: true;
}

/** The computed results of one document's fields. */
export interface ComputedFields {
	/**
	 * What `field` of `paragraph` shows; undefined for a field this package does not compute, or
	 * one whose switches it does not evaluate: such a field keeps its saved result.
	 */
	result(
		field: Pick<FieldResultSpan, 'from' | 'instr'>,
		paragraph: Paragraph,
	): ComputedFieldResult | undefined;
	/** The language of the run that shows `field`'s result, styles included (`fieldResultLanguage`). */
	language(field: Pick<FieldResultSpan, 'from'>, paragraph: Paragraph): string | undefined;
}

const CHARFORMAT = /\*\s*charformat\b/i;

/** The language the result of the field at run `from` takes: its first result run's. */
function resultLanguage(model: DocumentModel, paragraph: Paragraph, from: number) {
	let run = paragraph.runs[from];
	for (const next of paragraph.runs.slice(from)) {
		if (next.field) {
			run = next;
			break;
		}
		if (next.fieldChar === 'end') break;
	}
	return run
		? fieldResultLanguage(run, {
				runCatalog: model.characterStyles,
				paragraphCatalog: model.paragraphStyles,
				paragraphStyleId: paragraph.style,
			})
		: undefined;
}

const DOC_INFO_NAMES = Object.keys(DOC_INFO_FIELD_MAP);

const normalizedFieldName = (instr: string): string => {
	const name = fieldName(instr);
	return name.startsWith('=') ? '=' : name;
};

/** Whether the complex field beginning at run `from` holds another field in its instruction. */
function hasNestedCode(paragraph: Paragraph, from: number): boolean {
	if (paragraph.runs[from]?.fieldChar !== 'begin') return false;
	for (const run of paragraph.runs.slice(from + 1)) {
		if (run.fieldChar === 'begin') return true;
		if (run.fieldChar) return false;
	}
	return false;
}

/** The names of the fields `computedFields` evaluates. */
export const COMPUTED_FIELD_NAMES: ReadonlySet<string> = new Set([
	'DOCPROPERTY',
	'DOCVARIABLE',
	...DOC_INFO_NAMES,
	'IF',
	'COMPARE',
	'QUOTE',
	'=',
	...AUTO_NUMBER_FIELDS,
	'LISTNUM',
	'SYMBOL',
	...STATISTIC_FIELD_NAMES,
]);

/**
 * The bookmark names (lower case) of `blocks`, the text boxes anchored in them included: a
 * cross-reference to a heading inside a text box finds its bookmark in Word. `between` are the
 * bookmarks whose start sits between blocks (`DocumentModel.blockBookmarks`).
 */
function bookmarkNames(
	blocks: readonly Block[],
	between: readonly [string, string][] = [],
): Set<string> {
	return new Set(
		[
			...documentParagraphs(blocks).flatMap((paragraph) => [
				...(paragraph.bookmarks ?? []),
				...textBoxBookmarks(paragraph),
			]),
			...between.map(([name]) => name),
		].map((name) => name.toLowerCase()),
	);
}

/**
 * Reads `model`'s computed fields; what each needs is worked out once, when first asked for. A
 * DOCPROPERTY that names no property keeps its result unless `errors` asks for Word's error text,
 * as an explicit Update Fields shows it: the layout and a save never turn a result into an error.
 * COMPARE and QUOTE are computed only for such an update, as Word draws their saved results.
 */
export function computedFields(
	model: DocumentModel,
	options: {
		errors?: boolean;
		/**
		 * `model.blocks` is a header, footer, note or text box story, not the main document: the
		 * automatic number fields show Word's "Main Document Only." there, and LISTNUM counts
		 * the story's own paragraphs.
		 */
		story?: boolean;
		/** Refresh saved values that Word replaces only when the user updates the field. */
		explicitUpdate?: boolean;
		bookmarkBlocks?: readonly Block[];
		/**
		 * Page reference results: a bookmark's page label by its lower-case name, and a `\p`
		 * field's text by `relativePageReferenceKey`.
		 */
		bookmarkPages?: ReadonlyMap<string, string>;
		sequences?: boolean;
		/** PAGE, NUMPAGES and SECTIONPAGES results, from a pagination of the body. */
		pages?: FieldPageLookup;
		/** DATE and TIME results, for this time (the layout draws those itself). */
		now?: Date;
		/** The machine's DATE and TIME pictures for fields without `\@` (`ClockFieldDefaults`). */
		clockDefaults?: ClockFieldDefaults;
		/** Formats `\#` number pictures of formulas, which keep their result without it. */
		numberPicture?: NumberPictureFormat;
		/** FILENAME's result: the name the host gives the file, if any. */
		fileName?: string;
		/** The table references of formulas (`formulaTableReferences`), read only for `errors`. */
		tableReferences?: (
			blocks: readonly Block[],
			knownBookmarks?: ReadonlySet<string>,
		) => (paragraph: Paragraph) => FormulaReferences | undefined;
	} = {},
): ComputedFields {
	let properties: DocumentPropertySet | undefined;
	let autoNumbers: Map<string, AutoNumberState> | undefined;
	let listNumbers: ListNumberFields | undefined;
	let bookmarks: Set<string> | undefined;
	let sequences: ReturnType<typeof sequenceFieldResults> | undefined;
	let tables: ((paragraph: Paragraph) => FormulaReferences | undefined) | undefined;
	return {
		language: (field, paragraph) => resultLanguage(model, paragraph, field.from),
		result(field, paragraph) {
			const name = normalizedFieldName(field.instr);
			if (options.pages && PAGE_FIELD_NAMES.has(name)) {
				const at = options.pages.at(paragraph.id, sourceOffset(paragraph, field.from));
				const text =
					at &&
					pageFieldResult(field.instr, {
						page: at.page,
						pageNumber: at.pageNumber,
						numPages: String(options.pages.numPages),
						sectionPages: String(at.sectionPages),
					});
				return text === undefined ? undefined : { text };
			}
			if (options.now && (name === 'DATE' || name === 'TIME'))
				return {
					text: dateFieldResult(
						name,
						field.instr,
						options.now,
						resultLanguage(model, paragraph, field.from),
						options.clockDefaults,
					),
				};
			if (STATISTIC_FIELD_NAMES.has(name)) {
				// Word recalculates these only when asked (F9, Update Field, printing).
				if (!options.errors) return undefined;
				const text = statisticFieldResult(name, field.instr, {
					model,
					properties: () => (properties ??= fieldProperties(model)),
					section:
						name === 'SECTION'
							? options.pages?.at(paragraph.id, sourceOffset(paragraph, field.from))?.section
							: undefined,
					fileName: options.fileName,
					numberPicture: options.numberPicture,
				});
				return text === undefined ? undefined : { text };
			}
			if (name === 'SEQ' && options.sequences) {
				const text = (sequences ??= sequenceFieldResults(model.blocks))
					.get(paragraph)
					?.get(field.from);
				return text === undefined ? undefined : { text };
			}
			if (options.bookmarkBlocks && (name === 'PAGEREF' || name === 'REF' || name === 'NOTEREF')) {
				if (name === 'PAGEREF' && options.bookmarkPages) {
					const reference = pageReference(field.instr);
					const text =
						reference &&
						options.bookmarkPages.get(
							reference.relative
								? relativePageReferenceKey(paragraph.id, field.from)
								: reference.bookmark,
						);
					if (text !== undefined) return { text };
				}
				const target = fieldTokens(field.instr)[1];
				if (target?.kind !== 'text' || !target.value) return undefined;
				bookmarks ??= bookmarkNames(options.bookmarkBlocks, model.blockBookmarks);
				if (bookmarks.has(target.value.toLowerCase())) return undefined;
				return {
					text:
						name === 'REF' ? 'Error! Reference source not found.' : 'Error! Bookmark not defined.',
					toggleBold: true,
				};
			}
			if (name === 'DOCPROPERTY') {
				const text = docPropertyResult(
					field.instr,
					(properties ??= fieldProperties(model)),
					resultLanguage(model, paragraph, field.from),
					options.numberPicture,
					options.explicitUpdate,
				);
				const error = text === UNKNOWN_PROPERTY || text === NO_PROPERTY_NAME;
				return text === undefined || (error && !options.errors) ? undefined : { text };
			}
			if (name === 'DOCVARIABLE')
				return docVariableResult(field.instr, model.documentVariables, options.errors);
			if (name in DOC_INFO_FIELD_MAP) {
				const text = docInfoFieldResult(
					field.instr,
					(properties ??= fieldProperties(model)),
					resultLanguage(model, paragraph, field.from),
				);
				return text === undefined ? undefined : { text };
			}
			if (name === 'IF' || name === 'COMPARE' || name === 'QUOTE') {
				// The instruction leaves out the nested fields' results, so it cannot be read alone.
				if (hasNestedCode(paragraph, field.from)) return undefined;
				// Word keeps what COMPARE and QUOTE last showed until an update asks again.
				if (name !== 'IF' && !options.errors) return undefined;
				const text =
					name === 'IF'
						? ifFieldResult(field.instr)
						: name === 'COMPARE'
							? compareFieldResult(field.instr)
							: quoteFieldResult(field.instr);
				return text === undefined ? undefined : { text };
			}
			if (name === '=') {
				// A formula over a nested field (`= {NUMPAGES} - 2`, 3319): the instruction leaves out
				// the nested result, so it read `= - 2` and wrote -2 over Word's 1 in the footer.
				if (hasNestedCode(paragraph, field.from)) return undefined;
				// Word recalculates a formula over table cells only when asked, as it does any field.
				const references =
					options.errors && options.tableReferences
						? (tables ??= options.tableReferences(
								model.blocks,
								// A bookmark of another story is known but not read: the field keeps its result.
								bookmarkNames(
									[...documentBlockLists(model).flat(), ...(options.bookmarkBlocks ?? [])],
									model.blockBookmarks,
								),
							))(paragraph)
						: undefined;
				const text = formulaFieldResult(field.instr, references, options.numberPicture, () =>
					resultLanguage(model, paragraph, field.from),
				);
				if (text === undefined) return undefined;
				const dollarTextError =
					text.length === DOLLAR_TEXT_RANGE_ERROR.length &&
					text.toLowerCase() === DOLLAR_TEXT_RANGE_ERROR.toLowerCase();
				if (!options.errors && (text === ZERO_DIVIDE_ERROR || dollarTextError)) return undefined;
				return dollarTextError || isUndefinedBookmarkError(text) ? { text, bold: true } : { text };
			}
			if (AUTO_NUMBER_FIELDS.has(name)) {
				if (options.story) return { text: MAIN_DOCUMENT_ONLY, bold: true };
				const state = (autoNumbers ??= autoNumberStates(model)).get(paragraph.id);
				const text = state && autoNumberResult(field.instr, state);
				return text === undefined ? undefined : { text };
			}
			if (name === 'SYMBOL') return symbolFieldResult(field.instr);
			if (name === 'LISTNUM') {
				listNumbers ??= computeListNumbering(model).listNumbers;
				const text = listNumbers.result(paragraph.id, field.from);
				return text === undefined ? undefined : { text };
			}
			return undefined;
		},
	};
}

/** The computed fields whose results do not depend on where they are in the main document. */
const STORY_FIELD_NAMES: ReadonlySet<string> = new Set([
	'DOCPROPERTY',
	'DOCVARIABLE',
	...DOC_INFO_NAMES,
	'IF',
	'=',
	'SYMBOL',
]);

/**
 * `model` with the cached result of every unlocked computed field brought up to date, in the
 * headers and footers and, with `body`, the main document. A field saved without a result
 * (Word saves AUTONUM, LISTNUM and SYMBOL so, and draws what they show) is left without one.
 * The counted fields (AUTONUM, LISTNUM) count the main document only, so a header or footer
 * keeps theirs. Returns `model` itself when nothing changed.
 */
export function refreshComputedFields(
	model: DocumentModel,
	options: { body?: boolean } = {},
): DocumentModel {
	const fields = computedFields(model);
	const story = (names: ReadonlySet<string>) => (blocks: Parameters<typeof withFieldResults>[0]) =>
		withFieldResults(blocks, (field, paragraph) => {
			if (!names.has(normalizedFieldName(field.instr))) return undefined;
			const result = fields.result(field, paragraph);
			return result && { text: result.text, charFormat: CHARFORMAT.test(field.instr) };
		});
	return withStoryBlocks(
		model,
		story(STORY_FIELD_NAMES),
		options.body ? story(COMPUTED_FIELD_NAMES) : undefined,
	);
}
