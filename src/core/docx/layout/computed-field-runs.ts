// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Draws the results of computed fields (DOCPROPERTY, AUTONUM, LISTNUM, SYMBOL...) in the layout
// input. Each run keeps its source length, so editor positions still map onto the document: a
// result replaces the text of the field's result runs, and a field Word saves without a result
// draws on its `end` marker, which takes one position like every field marker.
import { documentParagraphs } from '../cell-blocks';
import { noteReferencesInOrder } from '../notes';
import { computedFields, type ComputedFieldResult, type FieldPageLookup } from '../computed-fields';
import { fieldResultSpans, type FieldResultSpan } from '../field-result-spans';
import type { DocumentModel, Paragraph } from '../model';
import type {
	LayoutBlock,
	LayoutDocumentInput,
	LayoutNote,
	LayoutParagraph,
	LayoutRun,
} from './input';
import { reviewSourceLength } from './review-display';
import type { ListNumberResults } from './story-list-numbers';
import { allCapsText, smallCapsText } from '../caps-display';
import { dateFieldResult, type ClockFieldDefaults } from '../field-date';
import { fieldName } from '../field-runs';
import { fieldResultLanguage } from '../run-language';

/** A stretch of a paragraph's source positions and what it draws. */
interface Patch {
	from: number;
	to: number;
	result: ComputedFieldResult | undefined;
	/** The text the model holds there. */
	source: string;
}

/** Word takes the clock and picture from the nested DATE or TIME in a legacy form field. */
function formClockResult(
	field: FieldResultSpan,
	spans: readonly FieldResultSpan[],
	paragraph: Paragraph,
	model: DocumentModel,
	now: Date,
	clockDefaults: ClockFieldDefaults | undefined,
): ComputedFieldResult | undefined {
	if (fieldName(field.instr) !== 'FORMTEXT') return undefined;
	const type = paragraph.runs[field.from]?.formField?.textInput?.type;
	if (type !== 'currentDate' && type !== 'currentTime') return undefined;
	for (const nested of spans) {
		if (nested.from <= field.from || nested.to >= field.insertAt || nested.locked) continue;
		const name = fieldName(nested.instr);
		if (name !== 'DATE' && name !== 'TIME') continue;
		const run = paragraph.runs[field.runs[0] ?? field.from]!;
		const language = fieldResultLanguage(run, {
			runCatalog: model.characterStyles,
			paragraphCatalog: model.paragraphStyles,
			paragraphStyleId: paragraph.style,
		});
		return { text: dateFieldResult(name, nested.instr, now, language, clockDefaults) };
	}
	return undefined;
}

/** The source stretches of `paragraph` whose drawing a computed field changes. */
function patches(
	paragraph: Paragraph,
	fields: ReturnType<typeof computedFields>,
	model: DocumentModel,
	now: Date,
	clockDefaults: ClockFieldDefaults | undefined,
): Patch[] {
	if (!paragraph.runs.some((run) => run.field || run.fieldChar)) return [];
	const starts: number[] = [];
	let offset = 0;
	for (const run of paragraph.runs) {
		starts.push(offset);
		offset += reviewSourceLength(run);
	}
	const stretch = (at: number) => ({
		from: starts[at]!,
		to: starts[at]! + reviewSourceLength(paragraph.runs[at]!),
		source: paragraph.runs[at]!.text,
	});
	const found: Patch[] = [];
	const spans = fieldResultSpans(paragraph.runs, { resultless: true });
	for (const field of spans) {
		if (field.locked) continue;
		const result =
			formClockResult(field, spans, paragraph, model, now, clockDefaults) ??
			fields.result(field, paragraph);
		if (!result) continue;
		if (field.resultless) found.push({ ...stretch(field.to), result });
		else
			field.runs.forEach((at, index) =>
				found.push({ ...stretch(at), result: index === 0 ? result : undefined }),
			);
	}
	return found;
}

/** A layout run drawing `result` (or nothing) in place of its own text, at its source length. */
function patched(run: LayoutRun, patch: Patch, first: boolean): LayoutRun {
	const { result } = patch;
	const sourceLength = run.sourceLength ?? run.text.length;
	const text = first && result ? result.text : '';
	// A run drawn in capitals (`w:caps`) shows its result in capitals too, in French (France)
	// without the accents of the letters the formatting capitalised.
	return {
		...run,
		text:
			run.capsLanguage !== undefined
				? allCapsText(text, run.capsLanguage)
				: // A French (France) small caps run lost its accents the same way.
					run.smallCaps && run.text !== patch.source
					? smallCapsText(text, 'fr-FR')
					: text,
		sourceLength,
		...(first && result?.fontFamily ? { fontFamily: result.fontFamily } : {}),
		...(first && result?.fontSizePt ? { fontSizePt: result.fontSizePt } : {}),
		...(first && result?.keepLineSpacing ? { keepLineSpacing: true } : {}),
		...(first && result?.toggleBold ? { bold: !run.bold } : {}),
		...(first && result?.bold ? { bold: true } : {}),
	};
}

function paragraphWithResults(
	paragraph: LayoutParagraph,
	source: Paragraph | undefined,
	fields: ReturnType<typeof computedFields>,
	model: DocumentModel,
	now: Date,
	clockDefaults: ClockFieldDefaults | undefined,
): LayoutParagraph {
	const list = source ? patches(source, fields, model, now, clockDefaults) : [];
	if (!list.length) return paragraph;
	let offset = 0;
	let changed = false;
	const runs = paragraph.runs.map((run) => {
		if (run.synthetic) return run;
		const from = offset;
		offset += run.sourceLength ?? run.text.length;
		const patch = list.find((item) => from >= item.from && from < item.to);
		// Hidden text (`w:vanish`) draws nothing, whatever its result.
		if (!patch || run.hidden || run.object || (run.text === '' && patch.source !== '')) return run;
		changed = true;
		return patched(run, patch, from === patch.from);
	});
	return changed ? { ...paragraph, runs } : paragraph;
}

function hasAnyField(blocks: readonly DocumentModel['blocks'][number][]): boolean {
	for (let i = 0; i < blocks.length; i++) {
		const b = blocks[i]!;
		if (b.type === 'paragraph') {
			const runs = b.runs;
			for (let r = 0; r < runs.length; r++) {
				if (runs[r]!.field || runs[r]!.fieldChar) return true;
			}
		} else {
			for (let row = 0; row < b.rows.length; row++) {
				const cells = b.rows[row]!;
				for (let c = 0; c < cells.length; c++) {
					const cell = cells[c]!;
					for (let p = 0; p < cell.paragraphs.length; p++) {
						const runs = cell.paragraphs[p]!.runs;
						for (let r = 0; r < runs.length; r++) {
							if (runs[r]!.field || runs[r]!.fieldChar) return true;
						}
					}
					if (cell.sourceBlocks && hasAnyField(cell.sourceBlocks)) return true;
				}
			}
		}
	}
	return false;
}

/** A footnote or endnote story of a document, to compute the fields of its notes together. */
interface NoteStoryFields {
	fields: ReturnType<typeof computedFields>;
	model: DocumentModel;
	paragraphs: Map<string, Paragraph>;
}

/**
 * The fields of a document's footnotes or endnotes as one story, in the order the notes are
 * referenced, as Word counts them: LISTNUM runs on from note to note and AUTONUM shows
 * "Main Document Only."
 */
function noteStoryFields(
	model: DocumentModel,
	kind: 'footnote' | 'endnote',
): NoteStoryFields | undefined {
	const notes = kind === 'footnote' ? model.footnotes : model.endnotes;
	if (!notes?.length) return undefined;
	const byId = new Map(notes.map((note) => [note.id, note.blocks]));
	const order = [...noteReferencesInOrder(model.blocks, kind).keys()];
	const blocks = order.flatMap((id) => byId.get(id) ?? []);
	if (!hasAnyField(blocks)) return undefined;
	const story = { ...model, blocks };
	return {
		fields: computedFields(story, { story: true }),
		model: story,
		paragraphs: new Map(documentParagraphs(blocks).map((item) => [item.id, item])),
	};
}

/** `note` with the results of its paragraphs' computed fields. */
function withNoteResults(
	note: LayoutNote,
	story: NoteStoryFields,
	now: Date,
	clockDefaults: ClockFieldDefaults | undefined,
): LayoutNote {
	const results = (paragraph: LayoutParagraph) =>
		paragraphWithResults(
			paragraph,
			story.paragraphs.get(paragraph.id),
			story.fields,
			story.model,
			now,
			clockDefaults,
		);
	const paragraphs = note.paragraphs.map(results);
	if (paragraphs.every((paragraph, index) => paragraph === note.paragraphs[index])) return note;
	return { ...note, paragraphs };
}

/**
 * `input` with the results of `model`'s computed fields drawn in its paragraphs (in tables too).
 * `model` is the one `input` was adapted from. The input itself when nothing changes. `listNumbers`
 * gives the LISTNUM results when Word counts them through more than `model`.
 */
export function withComputedFieldRuns(
	input: LayoutDocumentInput,
	model: DocumentModel,
	bookmarkBlocks?: readonly DocumentModel['blocks'][number][],
	now = new Date(),
	bookmarkPages?: ReadonlyMap<string, string>,
	pages?: FieldPageLookup,
	clockDefaults?: ClockFieldDefaults,
	story = false,
	listNumbers?: ListNumberResults,
): LayoutDocumentInput {
	const noteFields = story ? undefined : noteStoryFields(model, 'footnote');
	const endFields = story ? undefined : noteStoryFields(model, 'endnote');
	if (!hasAnyField(model.blocks) && !noteFields && !endFields) return input;
	const fields = computedFields(model, {
		...(story && { story }),
		...(listNumbers && { listNumbers }),
		sequences: true,
		...(bookmarkBlocks && { bookmarkBlocks }),
		...(bookmarkPages && { bookmarkPages }),
		...(pages && { pages }),
	});
	const paragraphs = new Map(documentParagraphs(model.blocks).map((item) => [item.id, item]));
	const block = (item: LayoutBlock): LayoutBlock => {
		if (item.kind === 'paragraph') {
			const bodyParagraph = paragraphs.get(item.id);
			const endnoteParagraph = bodyParagraph ? undefined : endFields?.paragraphs.get(item.id);
			const own = endnoteParagraph
				? paragraphWithResults(
						item,
						endnoteParagraph,
						endFields!.fields,
						endFields!.model,
						now,
						clockDefaults,
					)
				: paragraphWithResults(item, bodyParagraph, fields, model, now, clockDefaults);
			return noteFields && own.footnotes?.length
				? {
						...own,
						footnotes: own.footnotes.map((note) =>
							withNoteResults(note, noteFields, now, clockDefaults),
						),
					}
				: own;
		}
		let changed = false;
		const rows = item.rows.map((row) => {
			const cells = row.cells.map((cell) => {
				const next = cell.paragraphs.map((paragraph) => block(paragraph) as LayoutParagraph);
				const blocks = cell.blocks?.map(block);
				if (
					next.every((paragraph, index) => paragraph === cell.paragraphs[index]) &&
					(blocks ?? []).every((child, index) => child === cell.blocks![index])
				)
					return cell;
				changed = true;
				return { ...cell, paragraphs: next, ...(blocks ? { blocks } : {}) };
			});
			return cells.every((cell, index) => cell === row.cells[index]) ? row : { ...row, cells };
		});
		return changed ? { ...item, rows } : item;
	};
	let changed = false;
	const sections = input.sections.map((section) => {
		const blocks = section.blocks.map(block);
		if (blocks.every((item, index) => item === section.blocks[index])) return section;
		changed = true;
		return { ...section, blocks };
	});
	return changed ? { ...input, sections } : input;
}
