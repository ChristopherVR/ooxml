// The headless mail merge: a document's MERGEFIELD fields filled from values, with repeating
// regions and HTML values, for a service that fills `.docx` templates without an editor. The
// field rules (switches, result formatting, IF and nested fields, fields across paragraphs) are
// the editor's mail merge (`project.ts`, `field-values.ts`); this module adds the template
// features around them.
import { rememberBlockCopies } from '../block-copies';
import { refreshComputedFields } from '../computed-fields';
import type { DocumentModel, Paragraph, PendingMediaPart } from '../model';
import { rememberMergeMedia } from '../merge-media';
import type { MergePicture } from './merge-pictures';
import type { MailMergeRecord } from './data-source';
import type { MergeFieldEvent } from './field-values';
import type { HtmlMergeIssue } from './html-content';
import { HtmlValues } from './html-values';
import { projectMerge } from './project';
import { regionRecords, type MergeRegionData, type MergeValues } from './region-data';
import {
	expandRegions,
	joinRegionSeams,
	withoutRegionMarkers,
	type MergeRegionInfo,
	type MergeRegionResult,
} from './regions';
import { forEachBlockList, mapBlockLists, type HeaderFooterSlot, type MergeStory } from './stories';

export type {
	HeaderFooterSlot,
	MergeRegionInfo,
	MergeRegionResult,
	MergeStory,
	HtmlMergeIssue,
	MergePicture,
};

export type { MergeRegionData, MergeRegionRecord, MergeValues } from './region-data';

export interface MergeFieldsData {
	values: MergeValues;
	regions?: MergeRegionData;
	/** The names whose values are HTML; any other value is plain text, whatever it holds. */
	html?: ReadonlyArray<string>;
}

export interface MergeFieldsOptions {
	/**
	 * Replace each field by its result (Word's Ctrl+Shift+F9). By default fields are kept where
	 * possible. An IF containing a table is replaced by the selected branch as document blocks.
	 */
	unlink?: boolean;
	/** Lock kept merge results against F9 updates until the field is unlocked in Word. */
	lockResults?: boolean;
	/** `empty` (default): an unmatched field shows nothing; `keep`: it keeps its current result. */
	missing?: 'empty' | 'keep';
	/** Remove the paragraphs left empty because every merge field in them was empty. */
	removeEmptyParagraphs?: boolean;
	/** Refresh the computed fields (DOCPROPERTY, IF, `=`, numbering fields) afterwards. */
	updateFields?: boolean;
	/**
	 * The locale of `\@` date pictures; without it each field follows its result run's language.
	 */
	locale?: string;
	/**
	 * What a kept field does with an HTML value holding blocks (paragraphs, a table). `unlink`
	 * (default): the field is replaced by the blocks. `field-result`: the field stays and the
	 * blocks become its result, from the paragraph holding the field code to the paragraph holding
	 * the field end, as Word saves a field whose result spans paragraphs.
	 */
	htmlBlocks?: 'unlink' | 'field-result';
}

export interface MergeFieldResult {
	name: string;
	story: MergeStory;
	/** In a header or footer, the section slot it fills. */
	slot?: HeaderFooterSlot;
	status: MergeFieldEvent['status'];
	/**
	 * Why the field was not filled (`missing`, `invalid`, `locked`, `unsupported`), or why a filled
	 * value was written as it is (a `\#` or `\@` picture its value does not match), or why it
	 * replaced its field although fields are kept (in a header or footer).
	 */
	reason?: string;
	region?: string;
	/** The region row, zero-based. */
	row?: number;
}

/**
 * Why a field filled in a header or footer is replaced by its value although fields are kept:
 * Word prints a MERGEFIELD kept there as «Name» in a document without mail merge settings, which
 * the merged document is.
 */
const HEADER_FOOTER_UNLINKED =
	'the field is replaced by its value: Word shows a merge field kept in a header or footer as its name';

const REASONS: Partial<Record<MergeFieldEvent['status'], string>> = {
	invalid: 'the field instruction could not be read',
	locked: 'the field is locked (w:fldLock) and keeps its result',
	unsupported: 'the merge does not evaluate this field, so it keeps its result',
};

function reasonOf(event: MergeFieldEvent, place: { region: string; row: number } | undefined) {
	if (event.status === 'filled') return event.reason && `the value is ${event.reason}`;
	if (event.status !== 'missing') return event.reason ?? REASONS[event.status];
	// The text counts rows from one, as a person does; `row` stays zero-based.
	return place
		? `no value named "${event.name}" in row ${place.row + 1} of region ${place.region} or in values`
		: `no value named "${event.name}"`;
}

export interface MergeFieldsResult {
	model: DocumentModel;
	/** Already attached to model for save. Pass explicitly if the model is cloned. */
	pendingMedia?: ReadonlyMap<string, PendingMediaPart>;
	results: MergeFieldResult[];
	regions: MergeRegionResult[];
	/** What an HTML value lost on the way in (refused pictures and links, flattened tables). */
	htmlIssues: HtmlMergeIssue[];
}

/** Each paragraph's story, and its header or footer slot. */
function paragraphStories(model: DocumentModel) {
	const stories = new Map<string, { story: MergeStory; slot?: HeaderFooterSlot }>();
	forEachBlockList(model, (blocks, list) => {
		const where = { story: list.story, ...(list.slot && { slot: list.slot }) };
		for (const block of blocks) if (block.type === 'paragraph') stories.set(block.id, where);
	});
	return stories;
}

const inHeaderOrFooter = (story: MergeStory | undefined) =>
	story === 'header' || story === 'footer';

const isBlank = (paragraph: Paragraph) =>
	paragraph.runs.every(
		(run) =>
			!run.text.trim() &&
			!run.image &&
			!run.break &&
			!run.noteReference &&
			!run.equation &&
			!run.ruby &&
			!run.fieldChar &&
			run.fieldCode === undefined,
	);

/**
 * Fills the MERGEFIELD fields of `model` from `data`. Returns a new model (the input is not
 * changed) that `loadDocx(...).save` writes, with one result per field.
 */
export function mergeFields(
	model: DocumentModel,
	data: MergeFieldsData,
	options: MergeFieldsOptions = {},
): MergeFieldsResult {
	const html = new HtmlValues(options.htmlBlocks === 'field-result' && !options.unlink);
	const htmlNames = new Set(data.html ?? []);
	const record = (values: MergeValues): MailMergeRecord =>
		Object.fromEntries(
			Object.entries(values).map(([key, value]) => [
				key,
				typeof value === 'object' && value !== null
					? html.placeholder(value)
					: htmlNames.has(key)
						? html.placeholder(String(value))
						: String(value ?? ''),
			]),
		);
	const values = record(data.values);
	const { rowsFor, places } = regionRecords(data.regions ?? {}, values, record);
	const expanded = expandRegions(model, rowsFor);
	const regionOf = new Map<string, { region: string; row: number }>();
	for (const [id, row] of expanded.scope) {
		const place = places.get(row);
		if (place) regionOf.set(id, place);
	}
	const stripped = withoutRegionMarkers(expanded.model);
	const stories = paragraphStories(stripped);
	const results: MergeFieldResult[] = [];
	const touched = new Set<string>();
	const projected = projectMerge(
		stripped,
		{ records: [values] },
		0,
		1,
		options.locale ? { locale: options.locale } : {},
		{
			keepFields: !options.unlink,
			lockResults: options.lockResults === true,
			missing: options.missing ?? 'empty',
			record: (blockId) => expanded.scope.get(blockId) ?? values,
			unlink: (text, blockId) =>
				(options.htmlBlocks !== 'field-result' && html.holdsBlocks(text)) ||
				inHeaderOrFooter(stories.get(blockId)?.story),
			observe: (event) => {
				touched.add(event.blockId);
				const place = regionOf.get(event.blockId);
				const where = stories.get(event.blockId) ?? { story: 'body' };
				const reason =
					reasonOf(event, place) ??
					(!options.unlink && event.status === 'filled' && inHeaderOrFooter(where.story)
						? HEADER_FOOTER_UNLINKED
						: undefined);
				results.push({
					name: event.name,
					...where,
					status: event.status,
					...(reason && { reason }),
					...(place && { region: place.region, row: place.row }),
				});
			},
		},
	);
	let merged = html.expand(joinRegionSeams(projected.model, expanded.seams, touched));
	if (options.removeEmptyParagraphs)
		merged = mapBlockLists(merged, (blocks, list) => {
			const kept = blocks.filter(
				(block) => block.type !== 'paragraph' || !touched.has(block.id) || !isBlank(block),
			);
			if (kept.length === blocks.length) return blocks;
			if (!kept.length || (list.cell && !kept.some((block) => block.type === 'paragraph')))
				return blocks.slice(0, 1);
			return kept;
		});
	if (options.updateFields !== false) merged = refreshComputedFields(merged);
	rememberBlockCopies(merged, expanded.copies);
	const pendingMedia = rememberMergeMedia(model, merged, html.pictures.media);
	return {
		model: merged,
		...(pendingMedia && { pendingMedia }),
		results,
		regions: expanded.regions,
		htmlIssues: [...html.issues],
	};
}
