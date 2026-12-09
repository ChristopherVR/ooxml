import { isContentControlLocked } from '../docx/content-control-model';
import { fieldFromOutside } from '../docx/field-notice';
import { fieldResultSpans } from '../docx/field-result-spans';
import { mergeFieldColumn } from '../docx/mail-merge/merge-field-column';
import type { DocumentModel, Paragraph, TextRun } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { docxParagraphLookup } from './docx';
import { inField } from './docx-run-guards';

/**
 * Headless Word field authoring (insert, remove), shared by MCP and other adapters. Both reach
 * every story by its paragraph ids, and edit each section's copy of a shared header or footer.
 */

/** An edit there would not be tracked, so the field tools leave tracked documents alone. */
const tracked = (model: DocumentModel, paragraph: Paragraph): boolean =>
	Boolean(model.trackChanges || paragraph.markRevision || paragraph.formatRevision);

/** A run in an inline control other than an unlocked rich text one, which holds text only. */
const inTextOnlyControl = (run: TextRun): boolean =>
	[...(run.outerContentControls ?? []), ...(run.contentControl ? [run.contentControl] : [])].some(
		(control) => control.kind !== 'richText' || isContentControlLocked(control, 'content'),
	);

/** Gives every other copy of a shared header or footer paragraph the runs of the edited one. */
function keepCopiesAlike(copies: readonly Paragraph[]): void {
	for (const copy of copies.slice(1)) copy.runs = structuredClone(copies[0]!.runs);
}

export interface DocxFieldInsertion {
	paragraphId: string;
	/** The run to split; the number of runs appends to the end of the paragraph. */
	runIndex: number;
	/** Where in the run's text, in UTF-16 code units: 0 is before its first character. */
	offset: number;
	/**
	 * The field code, such as ` MERGEFIELD FirstName \* MERGEFORMAT `. Fields whose result comes
	 * from outside the document (INCLUDETEXT, INCLUDEPICTURE, LINK, DDE, DDEAUTO...) are refused.
	 */
	instruction: string;
	/**
	 * The result shown until the field is updated; a MERGEFIELD shows `«Name»` by default. Fields
	 * that saving calculates (DATE, IF, DOCPROPERTY...) are written with the calculated result.
	 */
	result?: string | undefined;
}

/**
 * Inserts a simple field (`w:fldSimple`) into a paragraph: the run is split at `offset` and the
 * field's result takes the run's formatting, its content controls included. A field without a
 * result is written as the import reads an empty `w:fldSimple`: begin, instruction, separate and
 * end markers.
 */
export async function insertDocxField(bytes: Uint8Array, insertion: DocxFieldInsertion) {
	const { paragraphId, runIndex, offset, result } = insertion;
	const loaded = await loadDocx(bytes);
	const copies = docxParagraphLookup(loaded.model)(paragraphId);
	const paragraph = copies[0];
	const appends = runIndex === paragraph?.runs.length;
	const run = appends ? undefined : paragraph?.runs[runIndex];
	if (!paragraph || (!appends && !run)) throw new Error('Paragraph or run does not exist');
	if (
		tracked(loaded.model, paragraph) ||
		(run &&
			(inField(run) ||
				run.link ||
				inTextOnlyControl(run) ||
				run.equation ||
				run.image ||
				run.revision ||
				run.break ||
				run.noteReference ||
				run.noteMark))
	)
		throw new Error(
			'Fields can only be inserted in ordinary text runs: not in a field, a hyperlink, a tracked change or a content control other than an unlocked rich text one',
		);
	const text = run?.text ?? '';
	const low = text.charCodeAt(offset);
	if (
		!Number.isSafeInteger(offset) ||
		offset < 0 ||
		offset > text.length ||
		(low >= 0xdc00 && low <= 0xdfff)
	)
		throw new Error(`The offset must be a character position from 0 to ${text.length}`);
	const instr = insertion.instruction.trim();
	if (!instr) throw new Error('The field instruction is empty');
	if (fieldFromOutside(instr))
		throw new Error(
			'A field whose result comes from outside the document (a file, a link, another program, the user or the machine) is refused',
		);
	const name = mergeFieldColumn(instr);
	const shown = result ?? (name ? `«${name}»` : '');
	const { text: _text, ...format } = run ?? {};
	const like = (extra: TextRun): TextRun => ({ ...structuredClone(format), ...extra });
	const field: TextRun[] = shown
		? [
				like({
					text: shown,
					field: { instr, simple: true },
					fieldInstanceId: `${paragraph.id}:inserted-field`,
				}),
			]
		: [
				like({ text: '', fieldChar: 'begin' }),
				like({ text: '', fieldCode: ` ${instr} ` }),
				like({ text: '', fieldChar: 'separate' }),
				like({ text: '', fieldChar: 'end' }),
			];
	const before = text.slice(0, offset);
	const after = text.slice(offset);
	paragraph.runs.splice(
		runIndex,
		run ? 1 : 0,
		...(before ? [{ ...run, text: before }] : []),
		...field,
		...(after ? [like({ text: after })] : []),
	);
	keepCopiesAlike(copies);
	return { bytes: await loaded.save(), warnings: loaded.model.warnings };
}

export interface DocxFieldRemoval {
	paragraphId: string;
	/** Any run of the field: a marker, its instruction or its result. */
	runIndex: number;
	/** Keep the result as plain text (the default, as Word's Unlink does) or delete it too. */
	keepResult?: boolean | undefined;
}

/** Field properties a result run loses when it becomes plain text. */
const plain = (run: TextRun): TextRun => {
	const { field: _field, fieldInstanceId: _id, fieldFlags: _flags, ...rest } = run;
	return rest;
};

/**
 * Removes the innermost field of a paragraph that holds `runIndex`: its markers and instruction
 * go, and its result stays as text with its formatting unless `keepResult` is false. A complex
 * field's result keeps the fields nested in it. Fields that span paragraphs are not found.
 */
export async function removeDocxField(bytes: Uint8Array, removal: DocxFieldRemoval) {
	const { paragraphId, runIndex, keepResult = true } = removal;
	const loaded = await loadDocx(bytes);
	const copies = docxParagraphLookup(loaded.model)(paragraphId);
	const paragraph = copies[0];
	if (!paragraph) throw new Error('Paragraph does not exist');
	const span = fieldResultSpans(paragraph.runs, { resultless: true })
		.filter((item) => item.from <= runIndex && runIndex <= item.to)
		.sort((a, b) => a.to - a.from - (b.to - b.from))[0];
	if (!span)
		throw new Error('No field holds this run (a field that spans paragraphs cannot be removed)');
	if (
		tracked(loaded.model, paragraph) ||
		paragraph.runs.slice(span.from, span.to + 1).some((run) => run.revision)
	)
		throw new Error(
			'A field in a tracked change, or in a document tracking changes, is left as it is',
		);
	const simple = paragraph.runs[span.from]!.field?.simple === true;
	// A simple field is all result; a complex one keeps what lies between `separate` and `end`.
	const result =
		!keepResult || span.resultless
			? []
			: simple
				? paragraph.runs.slice(span.from, span.to + 1)
				: paragraph.runs.slice(span.insertAt, span.to);
	const kept = result.map((run) =>
		run.field?.instr === span.instr && !run.fieldChar ? plain(run) : run,
	);
	paragraph.runs.splice(span.from, span.to - span.from + 1, ...kept);
	keepCopiesAlike(copies);
	return { bytes: await loaded.save(), instruction: span.instr, warnings: loaded.model.warnings };
}
