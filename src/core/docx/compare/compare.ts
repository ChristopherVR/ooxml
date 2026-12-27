import { indexZipArchive } from '../../opc/zip-archive';
import { openZip } from '../../opc/zip-limits';
import type { Block, Comment, DocumentModel, Revision, TextRun } from '../model';
import { documentBlockLists, mapDocumentRevisionParagraphs } from '../document-paragraphs';
import { loadDocx } from '../parse';
import { hasUnmatchedTextBoxFallback } from '../patch-text-box-blocks';
import { parseRelationships, relationshipsPartFor } from '../../opc/index';
import { relationshipResolver } from '../relationship-allocator';
import { parseXml } from '../xml';
import {
	acceptAllRevisions,
	acceptRevision,
	findRevision,
	listRevisions,
} from '../revision-commands';
import { readCommentContent, type CommentContent } from './comment-content';
import { addOriginalParts } from './add-original-parts';
import { readDrawingSources } from './drawing-source';
import { trackLinkFields } from './link-fields';
import { OriginalParts } from './part-import';
import { alignSections } from './section-align';
import { baseBlocks, isolateRevisions, settleMoves } from './combine/revisions';
import { finishComments, planImportedComments, sharedComments } from './comments';
import { createContext, revisionDate } from './context';
import { annotateFormatSignatures } from './effective-format';
import { compareHeadersAndFooters } from './header-footer';
import { simpleHeaderFooterLinks, type SimpleHeaderFooterLinks } from './header-footer-links';
import { compareNotes, prepareNoteComparison } from './notes';
import { hasUnrecordedMoves, markParagraphMoves } from './paragraph-moves';
import { compareSections } from './section-format';
import { compareWholeStory } from './story';
import { markTextMoves } from './text-moves';
import { tableLayout } from './table';
import { compareStoryTextBoxes, countTextBoxes } from './text-boxes';
import {
	UNCOMPARED_DOCUMENT_PARTS,
	type CombineDocumentsOptions,
	type CombineDocumentsResult,
	type CompareDocumentsOptions,
	type CompareDocumentsResult,
} from './types';

async function unmatchedHeaderFooters(
	bytes: Uint8Array,
	model: DocumentModel,
): Promise<Set<string>> {
	const parts = new Set<string>();
	for (const section of model.sections ?? [])
		for (const slots of [section.headers, section.footers])
			for (const story of [slots?.default, slots?.first, slots?.even])
				if (
					story?.partName &&
					story.blocks.some(
						(block) =>
							block.type === 'paragraph' && block.runs.some((run) => run.image?.textBoxContent),
					)
				)
					parts.add(story.partName);
	const unmatched = new Set<string>();
	if (!parts.size) return unmatched;
	const archive = await openZip(bytes);
	for (const part of parts) {
		const xml = await archive.file(part)?.async('string');
		const rels = parseRelationships(
			await archive.file(relationshipsPartFor(part))?.async('string'),
		);
		if (!xml || hasUnmatchedTextBoxFallback(parseXml(xml), relationshipResolver(rels)))
			unmatched.add(part);
	}
	return unmatched;
}

/** Keeps a paragraph break whose tracked mark cannot be resolved (the end of a story). */
function keepMark(model: DocumentModel, id: string): DocumentModel {
	return mapDocumentRevisionParagraphs(model, (paragraph) => {
		if (paragraph.markRevision?.id !== id) return paragraph;
		const { markRevision: _resolved, ...rest } = paragraph;
		return rest;
	});
}

/**
 * Every tracked change of a document accepted, as Word does before comparing ("Word will consider
 * these changes accepted for the purpose of the comparison").
 */
export function acceptForComparison(model: DocumentModel, warnings: string[]): DocumentModel {
	if (!listRevisions(model).length) return model;
	try {
		return acceptAllRevisions(model);
	} catch {
		let current = model;
		for (const entry of listRevisions(model).reverse()) {
			if (!findRevision(current, entry.id)) continue;
			try {
				current = acceptRevision(current, entry.id);
			} catch {
				current = keepMark(current, entry.id);
				const message =
					'A tracked paragraph mark that could not be accepted was kept before comparing.';
				if (!warnings.includes(message)) warnings.push(message);
			}
		}
		return current;
	}
}

/** Ids of the body paragraphs (table cells included) that hold a picture or drawing. */
function picturedParagraphs(model: DocumentModel): string[] {
	const ids: string[] = [];
	const visit = (blocks: Block[]) => {
		for (const block of blocks)
			if (block.type === 'table')
				for (const row of block.rows) for (const cell of row) visit(cell.paragraphs);
			else if (block.runs.some((run) => run.image)) ids.push(block.id);
	};
	visit(model.blocks);
	return ids;
}

/** Whether a comment both copies have is resolved in one of them only (the revised one stays). */
function sharedStateDiffers(
	before: readonly Comment[] | undefined,
	after: readonly Comment[] | undefined,
	shared: ReadonlyMap<string, string>,
): boolean {
	const twins = new Map((after ?? []).map((comment) => [comment.id, comment]));
	return (before ?? []).some((comment) => {
		const twin = twins.get(shared.get(comment.id) ?? '');
		return twin !== undefined && Boolean(twin.resolved) !== Boolean(comment.resolved);
	});
}

/** Paragraphs compared again as whole insertions before a save failure is final. */
const MAX_WHOLE_PARAGRAPHS = 64;

const toBytes = (input: Uint8Array | ArrayBuffer): Uint8Array =>
	input instanceof Uint8Array ? input : new Uint8Array(input);

/**
 * Word's Review > Compare: a new document whose content is the revised document, with what
 * changed since the original as tracked changes by `author`. Tracked changes already in either
 * document are accepted first. Paragraphs with the same text are aligned first; the paragraphs
 * between them are compared word by word (or character by character), paragraph marks included,
 * so a paragraph that only changed shows its changed words and a whole paragraph shows inserted or
 * deleted with its mark. Tables are compared row by row and cell by cell; formatting changes of
 * unchanged text are `w:rPrChange` revisions. See {@link UNCOMPARED_DOCUMENT_PARTS} for what is not compared.
 */
export async function compareDocuments(
	original: Uint8Array | ArrayBuffer,
	revised: Uint8Array | ArrayBuffer,
	options: CompareDocumentsOptions,
): Promise<CompareDocumentsResult> {
	const { conflicts: _none, ...result } = await compareInputs(original, revised, options);
	return result;
}

/**
 * Word's Review > Combine: both reviewed copies' tracked changes in one document, each still its
 * reviewer's, on the text the copies started from. What differs without tracking is marked as
 * changes by `author`. See `docs/docx/dev/compare.md` for how overlapping changes come out.
 */
export async function combineDocuments(
	original: Uint8Array | ArrayBuffer,
	revised: Uint8Array | ArrayBuffer,
	options: CombineDocumentsOptions,
): Promise<CombineDocumentsResult> {
	const { keepFormattingFrom = 'original', ...compared } = options;
	const result = await compareInputs(original, revised, compared, keepFormattingFrom);
	const seen = new Set<string>();
	const summary = { insertions: 0, deletions: 0, formatChanges: 0 };
	const reviewers = new Map<string, number>();
	for (const { id, kind, author } of listRevisions(result.model)) {
		const key = `${kind}:${id}`;
		if (seen.has(key)) continue;
		seen.add(key);
		if (kind === 'insert' || kind === 'moveTo' || kind === 'cellInsert') summary.insertions++;
		else if (kind === 'delete' || kind === 'moveFrom' || kind === 'cellDelete') summary.deletions++;
		else summary.formatChanges++;
		reviewers.set(author, (reviewers.get(author) ?? 0) + 1);
	}
	return {
		...result,
		summary,
		reviewers: [...reviewers].map(([author, changes]) => ({ author, changes })),
	};
}

/** Whether the engine recorded a revision itself (`createContext` numbers them `compare-n`). */
const recordedHere = (revision: Revision) => revision.id.startsWith('compare-');

async function compareInputs(
	original: Uint8Array | ArrayBuffer,
	revised: Uint8Array | ArrayBuffer,
	options: CompareDocumentsOptions,
	combineFormatting?: 'original' | 'revised',
): Promise<CompareDocumentsResult & Pick<CombineDocumentsResult, 'conflicts'>> {
	const [originalDocument, revisedDocument] = await Promise.all([
		loadDocx(toBytes(original)),
		loadDocx(toBytes(revised)),
	]);
	const accepted: string[] = [];
	const combining = combineFormatting !== undefined;
	const originalAccepted = combining
		? isolateRevisions(originalDocument.model)
		: acceptForComparison(originalDocument.model, accepted);
	const after = combining
		? revisedDocument.model
		: acceptForComparison(revisedDocument.model, accepted);
	const shared = combining
		? sharedComments(originalAccepted.comments, after.comments)
		: new Map<string, string>();
	const granularity = options.granularity ?? 'word';
	const compareFormatting = options.compareFormatting ?? true;
	const compareHeaders = options.compareHeaders ?? true;
	const compareFootnotes = options.compareFootnotes ?? true;
	const compareTextBoxes = options.compareTextBoxes ?? true;
	const compareComments = options.compareComments ?? true;
	const compareMoves = options.compareMoves ?? true;
	const allTextMoves = options.allTextMoves ?? false;
	// Formatting is compared as each document's styles resolve it, not as its XML spells it out.
	if (compareFormatting)
		for (const model of [originalAccepted, after]) annotateFormatSignatures(model);
	const notes = prepareNoteComparison(
		originalAccepted,
		after,
		granularity,
		combining
			? { original: baseBlocks(originalAccepted.blocks), revised: baseBlocks(after.blocks) }
			: undefined,
	);
	const archivePartNames = (input: typeof revised) => {
		let partNames: ReadonlySet<string> | undefined;
		return () => {
			if (partNames) return partNames;
			try {
				const index = indexZipArchive(toBytes(input));
				return (partNames ??= index
					? new Set(index.order.map((name) => name.toLowerCase()))
					: undefined);
			} catch {
				return undefined;
			}
		};
	};
	const revisedPartNames = archivePartNames(revised);
	const before = notes.normalized;
	const noLinks: SimpleHeaderFooterLinks = new Map();
	const [unmatchedOriginalStories, unmatchedRevisedStories, originalLinks, revisedLinks] =
		await Promise.all([
			unmatchedHeaderFooters(toBytes(original), before),
			unmatchedHeaderFooters(toBytes(revised), after),
			// A combination aligns stories with links like any other.
			combining ? noLinks : simpleHeaderFooterLinks(toBytes(original), before),
			combining ? noLinks : simpleHeaderFooterLinks(toBytes(revised), after),
		]);
	const originalTextBoxCount = countTextBoxes(before);
	const revisedTextBoxCount = countTextBoxes(after);
	const parts = await OriginalParts.open(toBytes(original), revisedPartNames());
	const drawingSources = await readDrawingSources(parts, before);
	const commentContent = compareComments
		? await readCommentContent(toBytes(original), parts)
		: new Map<string, CommentContent>();
	// The writer refuses to re-split a paragraph whose runs carry properties it cannot rebuild;
	// such a paragraph is compared again shown inserted whole, which keeps its runs as they are.
	const sourceLayouts = new Map<string, string>();
	const addLayouts = (blocks: Block[]): void => {
		for (const block of blocks)
			if (block.type === 'table') {
				sourceLayouts.set(block.id, tableLayout(block));
				for (const row of block.rows) for (const cell of row) addLayouts(cell.sourceBlocks ?? []);
			}
	};
	addLayouts(documentBlockLists(revisedDocument.model).flat());
	const whole = new Set<string>();
	for (;;) {
		const warnings = [...accepted];
		const importedComments = planImportedComments(before, after, commentContent, shared);
		const combine = combineFormatting && {
			formatting: combineFormatting,
			conflicts: { text: 0, formatting: 0 },
			deletedMoves: new Map<TextRun, Revision>(),
			overlappingMoves: new Map<string, string>(),
		};
		// Without comment comparison the original's comments are not carried into the result.
		const importCommentAnchor = compareComments ? importedComments.importAnchor : () => undefined;
		if (whole.size)
			warnings.push(
				'Paragraphs whose runs carry formatting the writer cannot split are shown inserted whole, with the original text deleted.',
			);
		const context = createContext({
			author: options.author,
			date: revisionDate(options.date),
			granularity,
			compareFormatting,
			compareTextBoxes,
			revised: after,
			original: before,
			importCommentAnchor,
			canImportNote: (reference) => notes.stories.has(reference.kind + ':' + reference.id),
			drawingSources,
			sourceLayouts,
			whole,
			warnings,
			combine,
		});
		if (sharedStateDiffers(before.comments, after.comments, shared))
			context.omitted.add('comments');
		const boxes = compareStoryTextBoxes(before.blocks, after.blocks, context, compareWholeStory);
		const body = compareWholeStory(
			boxes.original,
			boxes.revised,
			context,
			compareTextBoxes && originalTextBoxCount > 0 && revisedTextBoxCount > 0,
		);
		const blocks = compareMoves
			? combining
				? markTextMoves(body, context, allTextMoves, recordedHere)
				: markTextMoves(
						markParagraphMoves(before.blocks, after.blocks, body, context),
						context,
						allTextMoves,
					)
			: body;
		const aligned = alignSections(before.sections, after.sections, blocks, context);
		const forced = aligned.force.filter((id) => !whole.has(id));
		if (forced.length && whole.size + forced.length <= MAX_WHOLE_PARAGRAPHS) {
			for (const id of forced) whole.add(id);
			continue;
		}
		const sectionsBefore = aligned.alignment?.before ?? before.sections;
		const sectionsAfter = aligned.alignment?.after ?? after.sections;
		const { sections: stories, complete } = compareHeaders
			? compareHeadersAndFooters(
					sectionsBefore,
					sectionsAfter,
					context,
					revisedPartNames,
					{
						original: Boolean(before.evenAndOddHeaders),
						revised: Boolean(after.evenAndOddHeaders),
					},
					unmatchedOriginalStories,
					unmatchedRevisedStories,
					{ original: originalLinks, revised: revisedLinks },
					aligned.alignment,
				)
			: { sections: sectionsAfter, complete: false };
		const sections = compareSections(sectionsBefore, stories, blocks, context);
		if (before.evenAndOddHeaders !== after.evenAndOddHeaders) context.omitted.add('sections');
		const comparedNotes = compareNotes(
			notes,
			after,
			documentBlockLists({
				...after,
				blocks,
				...(sections && { sections }),
				footnotes: [],
				endnotes: [],
				footnoteSeparators: {},
			}).flat(),
			context,
			compareFootnotes,
		);

		const result: DocumentModel = trackLinkFields(
			structuredClone({ ...after, ...comparedNotes, blocks, ...(sections && { sections }) }),
		);
		if (combine) {
			const apart = settleMoves(result);
			const overlapping = [...combine.overlappingMoves.values()].filter((name) => !apart.has(name));
			combine.conflicts.text += apart.size + overlapping.length;
		}
		if (context.importedTableStyles.size)
			result.tableStyles = {
				warnings: after.tableStyles?.warnings ?? [],
				styles: {
					...after.tableStyles?.styles,
					...Object.fromEntries(structuredClone([...context.importedTableStyles])),
				},
			};
		const commentsShown = finishComments(result, importedComments, before, commentContent);
		let bytes: Uint8Array;
		try {
			bytes = await revisedDocument.save(result);
		} catch (error) {
			const id = /^Cannot edit paragraph (\S+?):/.exec((error as Error).message)?.[1];
			// Other refusals (a picture the writer cannot replace in place) name no paragraph:
			// every paragraph with a picture is then shown whole, once.
			const added = id ? [id] : picturedParagraphs(after).filter((item) => !whole.has(item));
			if (!added.length || whole.has(added[0]!) || whole.size >= MAX_WHOLE_PARAGRAPHS) throw error;
			for (const item of added) whole.add(item);
			continue;
		}
		bytes = await addOriginalParts(bytes, result, parts);
		const reloaded = await loadDocx(bytes);
		return {
			bytes,
			model: reloaded.model,
			summary: context.summary,
			warnings,
			conflicts: combine?.conflicts ?? { text: 0, formatting: 0 },
			notCompared: UNCOMPARED_DOCUMENT_PARTS.filter((part) => {
				if (part === 'headersAndFooters') return !complete;
				if (part === 'notes') return !compareFootnotes || context.omitted.has(part);
				if (part === 'comments')
					return !compareComments || !commentsShown || context.omitted.has(part);
				if (part === 'textBoxes')
					// Each box is compared in place, or shown deleted or inserted whole.
					return (
						!compareTextBoxes ||
						context.omitted.has(part) ||
						context.textBoxesMatched + countTextBoxes(result, 'delete') !== originalTextBoxCount ||
						context.textBoxesMatched + countTextBoxes(result, 'insert') !== revisedTextBoxCount
					);
				if (part === 'moves')
					return (
						!compareMoves ||
						hasUnrecordedMoves(blocks, allTextMoves, combining ? recordedHere : undefined)
					);
				if (part === 'sections' || part === 'tableFormatting')
					return !context.compareFormatting || context.omitted.has(part);
				if (part === 'paragraphFormatting')
					return !context.compareFormatting || context.omitted.has(part);
				return true;
			}),
		};
	}
}
