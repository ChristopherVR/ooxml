// Keep document-wide cached-result updates separate from the field reader. A mail merge
// preview evaluates individual fields and loads the full update pass only when merging.
import {
	COMPUTED_FIELD_NAMES,
	STORY_FIELD_NAMES,
	computedFields,
	normalizedFieldName,
} from './computed-fields';
import { fieldResultSpans, replaceFieldResult, type FieldResultSpan } from './field-result-spans';
import { withStoryBlocks, type StoryBlocks } from './field-stories';
import type { Block, DocumentModel, Paragraph, Table, TextRun } from './model';

/** A field's new result: its text, and whether it takes the field name's formatting. */
export interface FieldUpdate {
	text: string;
	charFormat?: boolean;
}

/** Gives an unlocked field its result, or undefined to keep the one it has. */
export type FieldEvaluator = (
	field: FieldResultSpan,
	/** The paragraph the field is in, as it was before any of its fields were updated. */
	paragraph: Paragraph,
) => FieldUpdate | undefined;

/** Layout can show a result on the closing marker of a field that has no saved result slot. */
export function paragraphWithResults(
	paragraph: Paragraph,
	evaluate: FieldEvaluator,
	displayResultless = false,
): Paragraph {
	let runs: readonly TextRun[] = paragraph.runs;
	// From the last field back, so an edit never moves the runs of a field still to be done.
	const start = (field: FieldResultSpan) => field.runs[0] ?? field.insertAt;
	for (const field of fieldResultSpans(runs, { resultless: displayResultless }).sort(
		(a, b) => start(b) - start(a),
	)) {
		const update = field.locked ? undefined : evaluate(field, paragraph);
		if (!update) continue;
		if (field.resultless) {
			const next = [...runs];
			next[field.to] = { ...next[field.to]!, text: update.text };
			runs = next;
		} else {
			runs = replaceFieldResult(runs, field, update.text, update.charFormat === true) ?? runs;
		}
	}
	return runs === paragraph.runs ? paragraph : { ...paragraph, runs: [...runs] };
}

/**
 * A table with its cells' results set, in the tables nested in a cell too (they are the cell's
 * source blocks; its own paragraphs are `paragraphs`). The table itself when nothing changed.
 */
function tableWithResults(table: Table, update: (paragraph: Paragraph) => Paragraph): Table {
	let changed = false;
	const rows = table.rows.map((row) =>
		row.map((cell) => {
			const paragraphs = cell.paragraphs.map(update);
			const sourceBlocks = cell.sourceBlocks?.map((item) =>
				item.type === 'table' ? tableWithResults(item, update) : item,
			);
			if (
				paragraphs.every((item, index) => item === cell.paragraphs[index]) &&
				(sourceBlocks ?? []).every((item, index) => item === cell.sourceBlocks![index])
			)
				return cell;
			changed = true;
			return { ...cell, paragraphs, ...(sourceBlocks ? { sourceBlocks } : {}) };
		}),
	);
	return changed ? { ...table, rows } : table;
}

/**
 * The blocks with every unlocked field result that `evaluate` answers set to its answer.
 * Unchanged paragraphs and tables are returned as they are, so the writer keeps their XML.
 */
export function withFieldResults(blocks: readonly Block[], evaluate: FieldEvaluator): Block[] {
	return mapFieldParagraphs(blocks, (paragraph) => paragraphWithResults(paragraph, evaluate));
}

/** In a repeating header or footer, page fields inside text boxes also take the page's values. */
export function mapStoryFields(
	blocks: Block[],
	update: (paragraph: Paragraph) => Paragraph,
): Block[] {
	return mapFieldParagraphs(blocks, (p) => {
		const paragraph = update(p);
		let runs = paragraph.runs;
		for (const [index, run] of paragraph.runs.entries()) {
			const content = run.image?.textBoxContent;
			if (!run.image || !content) continue;
			const nested = mapStoryFields(content.blocks, update);
			if (nested === content.blocks) continue;
			if (runs === paragraph.runs) runs = [...runs];
			runs[index] = {
				...run,
				image: { ...run.image, textBoxContent: { ...content, blocks: nested } },
			};
		}
		return runs === paragraph.runs ? paragraph : { ...paragraph, runs };
	});
}

/** Retain unchanged tables and block lists so their XML and layout can be reused. */
function mapFieldParagraphs(
	blocks: readonly Block[],
	update: (paragraph: Paragraph) => Paragraph,
): Block[] {
	let changed = false;
	const next = blocks.map((block): Block => {
		const updated = block.type === 'paragraph' ? update(block) : tableWithResults(block, update);
		changed ||= updated !== block;
		return updated;
	});
	return changed ? next : (blocks as Block[]);
}

const CHARFORMAT = /\*\s*charformat\b/i;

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
	const story =
		(names: ReadonlySet<string>): StoryBlocks =>
		(blocks) =>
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
