import { cellSourceBlocks } from '../docx/cell-blocks';
import { deepEqual } from '../docx/deep-equal';
import { createDocument, type Block, type DocumentModel, type Paragraph } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';

/** The headers or footers of every section: which section, which pages, the part and its blocks. */
const sectionStories = (model: DocumentModel, kind: 'headers' | 'footers') =>
	(model.sections ?? []).flatMap((section, index) =>
		Object.entries(section[kind] ?? {}).flatMap(([type, content]) =>
			content ? [{ section: index, type, part: content.partName, blocks: content.blocks }] : [],
		),
	);

/**
 * Headless Word operations, shared by MCP and other automation adapters. The body's blocks hold
 * its tables (nested ones in a cell's `sourceBlocks`) and text boxes (a run's
 * `image.textBoxContent`); headers, footers and notes are listed beside them.
 */
export async function inspectDocx(bytes: Uint8Array) {
	const { model } = await loadDocx(bytes);
	return {
		blocks: model.blocks,
		headers: sectionStories(model, 'headers'),
		footers: sectionStories(model, 'footers'),
		footnotes: model.footnotes ?? [],
		endnotes: model.endnotes ?? [],
		properties: model.properties,
		warnings: model.warnings,
	};
}

/**
 * The paragraphs the run tools reach: the body's, its tables' (nested ones too), the headers',
 * footers', footnotes' and endnotes', and those of the text boxes in any of them. Their ids are
 * the model's, which name the story: `wordheader1xml-p0`, `fn2-p0`, `txbx5-p0`, `t3-r0c0p1`, or
 * `t3-r0c0-nested0-r0c0p0` in a nested table.
 */
export function docxParagraphs(model: DocumentModel): Paragraph[] {
	const found = new Set<Paragraph>();
	const visit = (blocks: readonly Block[]) => {
		for (const block of blocks)
			if (block.type === 'table')
				for (const row of block.rows) for (const cell of row) visit(cellSourceBlocks(cell));
			else {
				found.add(block);
				for (const run of block.runs)
					if (run.image?.textBoxContent) visit(run.image.textBoxContent.blocks);
			}
	};
	visit(model.blocks);
	for (const kind of ['headers', 'footers'] as const)
		for (const story of sectionStories(model, kind)) visit(story.blocks);
	for (const note of [...(model.footnotes ?? []), ...(model.endnotes ?? [])]) visit(note.blocks);
	return [...found];
}

/**
 * The paragraphs of the body and its tables' cells, as the structure, content control and format
 * tools reach them: those edit one paragraph, while a header shared by several sections has a copy
 * in each (see `docxParagraphLookup`).
 */
export const docxBodyParagraphs = (model: DocumentModel): Paragraph[] =>
	model.blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block]
			: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
	);

/**
 * Finds the paragraphs with an id: one, or each section's copy of a header or footer part that
 * several sections share, which saving requires to be edited alike. An id two different
 * paragraphs carry (copied text boxes) is refused.
 */
export function docxParagraphLookup(model: DocumentModel): (id: string) => Paragraph[] {
	const byId = new Map<string, Paragraph[]>();
	for (const paragraph of docxParagraphs(model))
		byId.set(paragraph.id, [...(byId.get(paragraph.id) ?? []), paragraph]);
	return (id) => {
		const found = byId.get(id) ?? [];
		if (found.some((paragraph) => !deepEqual(paragraph, found[0])))
			throw new Error(`Paragraph id ${id} names more than one paragraph`);
		return found;
	};
}

export async function createDocx(paragraphs: readonly string[]): Promise<Uint8Array> {
	const model = createDocument();
	if (paragraphs.length)
		model.blocks = paragraphs.map((text, i) => ({
			type: 'paragraph',
			id: `p${i + 1}`,
			runs: [{ text }],
		}));
	return saveDocx(model);
}

/** Edits a single ordinary text run without flattening paragraph formatting or fields. */
export async function setDocxRunText(
	bytes: Uint8Array,
	paragraphId: string,
	runIndex: number,
	text: string,
) {
	const loaded = await loadDocx(bytes);
	const copies = docxParagraphLookup(loaded.model)(paragraphId);
	const paragraph = copies[0];
	const run =
		Number.isSafeInteger(runIndex) && runIndex >= 0 ? paragraph?.runs[runIndex] : undefined;
	if (!run) throw new Error('Paragraph or run does not exist');
	if (
		loaded.model.trackChanges ||
		paragraph?.markRevision ||
		paragraph?.formatRevision ||
		run.equation ||
		run.image ||
		run.revision ||
		run.field ||
		run.fieldChar ||
		run.fieldCode !== undefined ||
		run.noteMark
	)
		throw new Error('Only ordinary text runs can be edited by this operation');
	for (const copy of copies) copy.runs[runIndex]!.text = text;
	return { bytes: await loaded.save(), warnings: loaded.model.warnings };
}

export interface DocxRunSuggestion {
	paragraphId: string;
	runIndex: number;
	text: string;
}

/**
 * Proposes run edits as Word tracked changes: each run's current text becomes a deletion and the
 * new text an insertion with the same formatting, both by `author`. Word, and the suite's Word
 * editor, show them as redlines the user accepts or rejects one by one. Run indexes refer to the
 * document as it is, before any of these suggestions.
 */
export async function suggestDocxRunText(
	bytes: Uint8Array,
	suggestions: readonly DocxRunSuggestion[],
	{
		author = 'Assistant',
		date = new Date().toISOString(),
	}: { author?: string; date?: string } = {},
) {
	const loaded = await loadDocx(bytes);
	const paragraphById = docxParagraphLookup(loaded.model);
	let next = 0;
	const revision = (kind: 'insert' | 'delete') => ({
		kind,
		author,
		date: date.replace(/\.\d+Z$/u, 'Z'),
		id: `assistant-${next++}`,
	});
	// Later runs first, so inserting a run never shifts an index still to be edited.
	const ordered = [...suggestions].sort((a, b) => b.runIndex - a.runIndex);
	for (const suggestion of ordered) {
		const copies = paragraphById(suggestion.paragraphId);
		const paragraph = copies[0];
		const index = suggestion.runIndex;
		const run = Number.isSafeInteger(index) && index >= 0 ? paragraph?.runs[index] : undefined;
		if (!paragraph || !run) throw new Error('Paragraph or run does not exist');
		if (
			run.equation ||
			run.image ||
			run.revision ||
			run.field ||
			run.fieldChar ||
			run.fieldCode !== undefined ||
			run.noteMark
		)
			throw new Error('Only ordinary text runs can be suggested');
		if (run.text === suggestion.text) continue;
		const inserted = {
			...structuredClone(run),
			text: suggestion.text,
			revision: revision('insert'),
		};
		const edit = [{ ...run, revision: revision('delete') }, inserted];
		for (const copy of copies) copy.runs.splice(index, 1, ...structuredClone(edit));
	}
	return { bytes: await loaded.save(), warnings: loaded.model.warnings };
}
