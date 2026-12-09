// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The compatibility notice for fields: Word shows a field's saved result until the field is
// updated, and so does this package; the notice names only the fields of a document whose result
// an update here does not recalculate as Word's would.
import { COMPUTED_FIELD_NAMES } from './computed-fields';
import { fieldName } from './field-runs';
import { formulaFieldResult } from './formula-field';
import type { Block, Paragraph } from './model';
import { PAGE_FIELD_NAMES } from './page-field-result';

/** Fields an update recalculates here (Update Field, Print Layout, PDF export). */
const UPDATED: ReadonlySet<string> = new Set([
	...COMPUTED_FIELD_NAMES,
	...PAGE_FIELD_NAMES,
	'DATE',
	'TIME',
	'TOC',
	'SEQ',
	'REF',
	'PAGEREF',
	'NOTEREF',
	'STYLEREF',
	'HYPERLINK',
	'INDEX',
	'TOA',
	'CITATION',
	'BIBLIOGRAPHY',
]);

/**
 * Fields with nothing to recalculate (entry markers, buttons, SET's hidden result, EQ, which is
 * drawn from its code), the legacy form fields (their own notice) and the mail merge fields, which
 * Word too shows as saved until a merge or a preview with a data source (Mailings does both).
 */
const NOTHING_TO_UPDATE: ReadonlySet<string> = new Set([
	'SET',
	'XE',
	'TA',
	'TC',
	'RD',
	'PRIVATE',
	'ADVANCE',
	'EQ',
	'MACROBUTTON',
	'GOTOBUTTON',
	'FORMTEXT',
	'FORMCHECKBOX',
	'FORMDROPDOWN',
	'MERGEFIELD',
	'MERGEREC',
	'MERGESEQ',
	'NEXT',
	'NEXTIF',
	'SKIPIF',
	'ASK',
	'FILLIN',
	'GREETINGLINE',
	'ADDRESSBLOCK',
]);

/** Fields whose result comes from outside the document: a file, a link, the user or the machine. */
const OUTSIDE: ReadonlySet<string> = new Set([
	'INCLUDETEXT',
	// Word still reads INCLUDE as INCLUDETEXT and IMPORT as INCLUDEPICTURE, their older names.
	'INCLUDE',
	'INCLUDEPICTURE',
	'IMPORT',
	'LINK',
	'DDE',
	'DDEAUTO',
	'DATABASE',
	'FILESIZE',
	'TEMPLATE',
	'USERNAME',
	'USERINITIALS',
	'USERADDRESS',
	'INFO',
]);

/**
 * Whether an instruction names a field whose result comes from outside the document (`OUTSIDE`).
 * Updating some of them makes Word read a file (INCLUDETEXT, INCLUDEPICTURE), reach a network path
 * (a UNC path sends the user's credentials) or start another program (LINK, DDE, DDEAUTO), so the
 * tools that write field instructions refuse all of them. The name is the instruction's leading
 * letters, so a name glued to its argument (`INCLUDETEXT"path"`) is caught too, and so is one
 * after the quotes and backslash Word 16 skips there (`"INCLUDETEXT"`, `\INCLUDETEXT`,
 * `"INCLUDE"TEXT`, which it reads as INCLUDE).
 */
export function fieldFromOutside(instr: string): boolean {
	return OUTSIDE.has(/^[\s"\\]*([a-z]+)/iu.exec(instr)?.[1]?.toUpperCase() ?? '');
}

function visitParagraphs(blocks: readonly Block[], visit: (paragraph: Paragraph) => void): void {
	for (const block of blocks) {
		if (block.type === 'paragraph') {
			visit(block);
			for (const run of block.runs) {
				const box = run.image?.textBoxContent?.blocks;
				if (box) visitParagraphs(box, visit);
			}
		} else
			for (const row of block.rows)
				for (const cell of row) {
					cell.paragraphs.forEach(visit);
					if (cell.sourceBlocks) visitParagraphs(cell.sourceBlocks, visit);
				}
	}
}

/** A formula this package cannot read, such as one naming a function Word has but it lacks. */
const FORMULA_UNREAD = '= (formulas the editor cannot evaluate)';

/** Stands in for table cells and bookmarks, to tell which formulas an update evaluates. */
const anyReference = () => [1];

/** The name a field is listed under: `=` formulas by whether this package evaluates them. */
function listedName(instr: string): string {
	const name = fieldName(instr);
	if (!name.startsWith('=')) return name;
	return formulaFieldResult(instr, anyReference, String) === undefined ? FORMULA_UNREAD : '=';
}

/** The names of the fields in `stories`, complex fields across paragraphs included. */
export function fieldNamesIn(stories: readonly (readonly Block[])[]): Set<string> {
	const names = new Set<string>();
	for (const blocks of stories) {
		const open: { code: string; inResult: boolean }[] = [];
		visitParagraphs(blocks, (paragraph) => {
			for (const run of paragraph.runs) {
				const top = open.at(-1);
				if (run.fieldChar === 'begin') open.push({ code: '', inResult: false });
				else if (run.fieldCode !== undefined && top && !top.inResult) top.code += run.fieldCode;
				else if (run.fieldChar === 'separate' || run.fieldChar === 'end') {
					if (top && !top.inResult) names.add(listedName(top.code));
					if (top) top.inResult = true;
					if (run.fieldChar === 'end') open.pop();
				} else if (run.field?.simple) names.add(listedName(run.field.instr));
			}
		});
	}
	names.delete('');
	return names;
}

/**
 * The notice for the fields of `stories` (the body, headers, footers, notes) whose result an
 * update here leaves as Word saved it, naming them; undefined when every field updates as in Word.
 */
export function fieldNotice(stories: readonly (readonly Block[])[]): string | undefined {
	const kept = [...fieldNamesIn(stories)]
		.filter((name) => !UPDATED.has(name) && !NOTHING_TO_UPDATE.has(name))
		.sort();
	if (!kept.length) return undefined;
	const outside = kept.filter((name) => OUTSIDE.has(name));
	const other = kept.filter((name) => !OUTSIDE.has(name));
	const parts = [
		...(outside.length ? [`${outside.join(', ')} (their source is outside the document)`] : []),
		...(other.length ? [`${other.join(', ')} (not recalculated by this editor)`] : []),
	];
	return `Some fields keep the result Word last saved when updated: ${parts.join('; ')}.`;
}
