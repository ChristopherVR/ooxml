import type { Block, Paragraph, TextRun } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { runPropertiesElement } from '../docx/run-properties-snapshot';
import { propertiesSignature } from '../docx/revision-properties';
import { buildXml } from '../docx/xml';
import { docxBodyParagraphs, docxParagraphLookup } from './docx';
import {
	assertSettled,
	deleteParagraph,
	insertParagraphs,
	type DocxEditContext,
	type DocxNewParagraph,
} from './docx-edit-paragraphs';
import { applyDocxRunFormat, type DocxRunFormat } from './docx-format';
import { refuseTracked } from './docx-paragraphs';
import { holdsMark, isOrdinaryRun, revisionsBy, trackedReplacement } from './docx-run-guards';

export type { DocxNewParagraph } from './docx-edit-paragraphs';

/**
 * One Word edit, as plain JSON an agent can send and a reviewer can read. Every paragraph id and
 * run index refers to the document as it was given, whatever the other edits of the batch add or
 * remove, so any of them can be left out without changing what the rest mean.
 */
export type DocxEdit =
	/** Replaces the text of an ordinary run, in any story, keeping its formatting. */
	| { op: 'setRunText'; paragraphId: string; runIndex: number; text: string }
	/** Sets or removes direct character formatting on ordinary runs, `lastRunIndex` included. */
	| {
			op: 'formatRuns';
			paragraphId: string;
			runIndex: number;
			lastRunIndex?: number | undefined;
			set: DocxRunFormat;
	  }
	/**
	 * Adds paragraphs after (the default) or before one of the body or of a table cell. Headings use
	 * the document's heading styles, list items continue the list they stand beside or start one,
	 * and other text is formatted like the paragraph beside it, or as body text beside a heading.
	 */
	| {
			op: 'insertParagraphs';
			paragraphId: string;
			position?: 'before' | 'after' | undefined;
			paragraphs: DocxNewParagraph[];
	  }
	/** Deletes a paragraph of the body or of a table cell. */
	| { op: 'deleteParagraph'; paragraphId: string };

export const DOCX_EDIT_LIMITS = { edits: 1000, paragraphs: 1000 } as const;

export interface DocxEditOptions {
	/** Write the edits as tracked changes by `author` instead of directly. */
	track?: { author?: string | undefined; date?: string | undefined } | undefined;
}

function fail(index: number, message: string): never {
	throw new Error(`Edit ${index + 1}: ${message}`);
}

/** What the edits of a batch do to one run. */
interface RunEdit {
	text?: string;
	set?: DocxRunFormat;
}

/** The runs that replace `run`: itself, changed, or its tracked deletion and insertion. */
function editedRuns(run: TextRun, edit: RunEdit, { revise }: DocxEditContext): TextRun[] {
	const next = structuredClone(run);
	if (edit.set) applyDocxRunFormat(next, edit.set);
	if (edit.text !== undefined) next.text = edit.text;
	if (!revise) return [next];
	if (next.text !== run.text) return trackedReplacement(run, next, revise);
	const before = runPropertiesElement(run);
	if (propertiesSignature(before) !== propertiesSignature(runPropertiesElement(next)))
		next.revision = revise('formatChange', { previousRunPropertiesXml: buildXml(before) });
	return [next];
}

/**
 * Applies `edits` to a document in one save, all of them or none: directly, or with `track` as
 * tracked changes the user accepts or rejects one by one. Accepting them all gives what the direct
 * edits write, and rejecting them all gives the document back. Two edits of the same text, or an
 * edit inside a paragraph that is also deleted, are refused, since the result would not be what
 * each of them says. A document tracking changes takes only tracked edits.
 */
export async function applyDocxEdits(
	bytes: Uint8Array,
	edits: readonly DocxEdit[],
	{ track }: DocxEditOptions = {},
) {
	if (!Array.isArray(edits)) throw new Error('Edits must be a list');
	if (edits.length > DOCX_EDIT_LIMITS.edits)
		throw new Error(`Make at most ${DOCX_EDIT_LIMITS.edits} edits per request`);
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	if (!track) refuseTracked(model);
	const context: DocxEditContext = {
		model,
		...(track && {
			revise: revisionsBy(track.author ?? 'Assistant', track.date ?? new Date().toISOString()),
		}),
	};
	const lookup = docxParagraphLookup(model);
	const body = new Map(docxBodyParagraphs(model).map((paragraph) => [paragraph.id, paragraph]));
	const inBody = (index: number, id: string): Paragraph =>
		body.get(id) ?? fail(index, 'Paragraph does not exist in the body or a table');

	// Everything is found and checked in the document as it is, before anything changes in it.
	const runEdits = new Map<Paragraph[], Map<number, RunEdit>>();
	const copiesOf = new Map<string, Paragraph[]>();
	const deleted = new Map<Paragraph, number>();
	const inserted: {
		index: number;
		anchor: Paragraph;
		before: boolean;
		items: DocxNewParagraph[];
	}[] = [];
	const editRun = (index: number, id: string, at: number, change: RunEdit) => {
		const copies = copiesOf.get(id) ?? lookup(id);
		copiesOf.set(id, copies);
		const run = Number.isSafeInteger(at) && at >= 0 ? copies[0]?.runs[at] : undefined;
		if (!run) fail(index, 'Paragraph or run does not exist');
		if (!isOrdinaryRun(run) || (!track && (copies[0]!.markRevision || copies[0]!.formatRevision)))
			fail(index, 'Only ordinary text runs can be edited');
		if (change.text !== undefined && holdsMark(run))
			fail(index, 'This run is a note reference or a break, which has no text to replace');
		const runs = runEdits.get(copies) ?? new Map<number, RunEdit>();
		runEdits.set(copies, runs);
		const earlier = runs.get(at) ?? {};
		if (Object.keys(change).some((key) => key in earlier))
			fail(index, 'An earlier edit already changes this text');
		runs.set(at, { ...earlier, ...change });
	};
	edits.forEach((edit: DocxEdit, index) => {
		switch (edit?.op) {
			case 'setRunText':
				if (typeof edit.text !== 'string') fail(index, 'The text must be a string');
				editRun(index, edit.paragraphId, edit.runIndex, { text: edit.text });
				return;
			case 'formatRuns': {
				const last = edit.lastRunIndex ?? edit.runIndex;
				if (!edit.set || !Object.values(edit.set).some((value) => value !== undefined))
					fail(index, 'Give at least one property to set or remove');
				if (!Number.isSafeInteger(last) || last < edit.runIndex || last - edit.runIndex > 10_000)
					fail(index, 'Invalid run range');
				for (let at = edit.runIndex; at <= last; at++)
					editRun(index, edit.paragraphId, at, { set: edit.set });
				return;
			}
			case 'insertParagraphs': {
				const anchor = inBody(index, edit.paragraphId);
				const items = edit.paragraphs;
				if (!Array.isArray(items) || !items.length || items.length > DOCX_EDIT_LIMITS.paragraphs)
					fail(index, `Insert 1 to ${DOCX_EDIT_LIMITS.paragraphs} paragraphs`);
				for (const item of items) {
					if (typeof item?.text !== 'string') fail(index, 'Paragraph text must be a string');
					if (item.heading !== undefined && ![1, 2, 3].includes(item.heading))
						fail(index, 'Heading levels are 1, 2 or 3');
					if (item.list !== undefined && item.list !== 'bullet' && item.list !== 'number')
						fail(index, 'A list is bullet or number');
				}
				assertSettled(anchor, 'insert');
				inserted.push({ index, anchor, before: edit.position === 'before', items });
				return;
			}
			case 'deleteParagraph': {
				const paragraph = inBody(index, edit.paragraphId);
				if (deleted.has(paragraph)) fail(index, 'An earlier edit already deletes this paragraph');
				assertSettled(paragraph, 'delete');
				deleted.set(paragraph, index);
				return;
			}
			default:
				fail(index, `Unknown edit: ${String((edit as { op?: unknown } | undefined)?.op)}`);
		}
	});
	for (const [copies] of runEdits)
		if (deleted.has(copies[0]!))
			fail(deleted.get(copies[0]!)!, 'Another edit changes text in the paragraph it deletes');

	for (const [copies, runs] of runEdits) {
		const next = copies[0]!.runs.flatMap((run, at) => {
			const change = runs.get(at);
			return change ? editedRuns(run, change, context) : [run];
		});
		for (const copy of copies) copy.runs = structuredClone(next);
	}
	// Paragraphs added after the same one follow each other in the order of the edits.
	const lastAdded = {
		before: new Map<Paragraph, Paragraph>(),
		after: new Map<Paragraph, Paragraph>(),
	};
	for (const { index, anchor, before, items } of inserted) {
		const side = lastAdded[before ? 'before' : 'after'];
		const last = side.get(anchor);
		const added = insertParagraphs(context, items, { anchor, before, last }, `inserted-${index}`);
		side.set(anchor, added.at(-1)!);
	}
	const gone = new Set<Block>();
	// In document order: a deletion at the end of a story looks at what is left before it.
	for (const paragraph of body.values()) {
		const index = deleted.get(paragraph);
		if (index === undefined) continue;
		try {
			deleteParagraph(context, paragraph, gone);
		} catch (error) {
			fail(index, error instanceof Error ? error.message : String(error));
		}
	}
	return { bytes: await loaded.save(), warnings: model.warnings };
}
