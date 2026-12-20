import { documentParagraphs } from '../cell-blocks';
import { fieldResultSpans } from '../field-result-spans';
import type { DocumentModel, Paragraph } from '../model';
import { formatNoteNumber } from '../notes';
import {
	pageReference,
	onPageReferenceText,
	relativePageReferenceKey,
	relativePageReferenceText,
} from '../page-reference-field';
import { textBoxBookmarks } from '../text-box-bookmarks';
import { pageNumbers, pageNumberValues, sectionPageCounts } from './page-fields';
import { PAGE_FIELD_NAMES, sourceOffset } from '../page-field-result';
import { runPositions } from '../inline-marker-positions';
import { anchorsCurrent } from '../text-anchors';
import { reviewSourceLength } from './review-display';
import { fieldName } from '../field-runs';
import { computedFields, type FieldPageLookup } from '../computed-fields';
import { printBlockPages } from './print-block-pages';
import { storyPageReferences, storyParagraphs, type StorySections } from './story-page-references';
import type { LayoutResult } from './result';

/** Where a referenced bookmark starts: its paragraph and, when known, its source offset there. */
export interface PageReferenceTarget {
	paragraphId: string;
	offset?: number;
	story?: { sectionIndex: number; textBox: boolean };
}

/** The source offset in `paragraph` of anchor position `position` (text-anchors.ts). */
function anchorSourceOffset(paragraph: Paragraph, position: number): number {
	const positions = runPositions(paragraph.runs);
	let index = 0;
	while (index + 1 < paragraph.runs.length && positions[index + 1]! <= position) index++;
	const run = paragraph.runs[index];
	const within = run ? Math.min(position - positions[index]!, reviewSourceLength(run)) : 0;
	return sourceOffset(paragraph, index) + Math.max(0, within);
}

/** Where the bookmarks referenced by unlocked, supported page fields start. */
export function pageReferenceTargets(
	model: DocumentModel,
	storyOnly = false,
): ReadonlyMap<string, PageReferenceTarget> {
	const names = new Set<string>();
	const paragraphs = documentParagraphs(model.blocks);
	function collect(paragraph: Paragraph) {
		for (const field of fieldResultSpans(paragraph.runs, { resultless: true })) {
			if (field.locked) continue;
			const reference = pageReference(field.instr);
			if (reference) names.add(reference.bookmark);
		}
	}
	if (!storyOnly) for (const paragraph of paragraphs) collect(paragraph);
	const stories = storyParagraphs(model);
	function collectStory(paragraph: Paragraph) {
		collect(paragraph);
		for (const run of paragraph.runs) {
			const box = run.image?.textBoxContent;
			if (box) for (const inner of documentParagraphs(box.blocks)) collectStory(inner);
		}
	}
	for (const paragraph of stories.keys()) collectStory(paragraph);
	const targets = new Map<string, PageReferenceTarget>();
	function locate(paragraph: Paragraph, sections?: StorySections) {
		// A bookmark inside a paragraph that spans pages is on the page holding its start.
		const anchors = anchorsCurrent(paragraph.runs, paragraph.bookmarkAnchors)
			? paragraph.bookmarkAnchors.anchors
			: [];
		for (const name of paragraph.bookmarks ?? []) {
			const key = name.toLowerCase();
			if (!names.delete(key)) continue;
			const start = anchors.find(
				(anchor) => anchor.edge === 'start' && !anchor.block && anchor.name.toLowerCase() === key,
			);
			targets.set(key, {
				paragraphId: paragraph.id,
				...(start && { offset: anchorSourceOffset(paragraph, start.offset) }),
				...(sections && { story: { sectionIndex: sections.last, textBox: false } }),
			});
		}
		if (sections)
			for (const anchor of anchors) {
				if (!anchor.block || anchor.edge !== 'start') continue;
				const key = anchor.name.toLowerCase();
				if (names.delete(key))
					targets.set(key, {
						paragraphId: paragraph.id,
						offset: 0,
						story: { sectionIndex: sections.last, textBox: false },
					});
			}
		// A bookmark inside a text box takes the page of the paragraph that anchors the box.
		for (const name of textBoxBookmarks(paragraph)) {
			const key = name.toLowerCase();
			if (names.delete(key))
				targets.set(key, {
					paragraphId: paragraph.id,
					...(sections && { story: { sectionIndex: sections.first, textBox: true } }),
				});
		}
	}
	if (names.size) {
		for (const paragraph of paragraphs) locate(paragraph);
		// A bookmark whose start sits between blocks takes the page of the paragraph it opens.
		for (const [name, id] of model.blockBookmarks ?? []) {
			const key = name.toLowerCase();
			if (names.delete(key)) targets.set(key, { paragraphId: id, offset: 0 });
		}
		if (names.size) for (const [paragraph, sections] of stories) locate(paragraph, sections);
	}
	return targets;
}

/**
 * What the page references show after `result`: each bookmark's page label by its name, and each
 * `\p` field's "above", "below" or "on page N" (in Word's display `language`) by
 * `relativePageReferenceKey`.
 */
export function pageReferenceLabels(
	model: DocumentModel,
	targets: ReadonlyMap<string, PageReferenceTarget>,
	result: LayoutResult,
	language?: string,
	storyOnly = false,
) {
	const labels = pageNumbers(model, result.pages);
	const pageOf = printBlockPages(result);
	const paragraphs = storyOnly ? [] : documentParagraphs(model.blocks);
	const order = new Map(paragraphs.map((paragraph, index) => [paragraph.id, index]));
	const references = new Map<string, string>();
	const located = new Map<string, { page: number; order: number; offset: number; label: string }>();
	for (const [name, target] of targets) {
		if (target.story) {
			const { sectionIndex, textBox } = target.story;
			const label = textBox
				? labels[
						result.pages.findIndex(
							(page) =>
								page.sectionIndex === sectionIndex || page.sectionIndices?.includes(sectionIndex),
						)
					]
				: formatNoteNumber(1, model.sections?.[sectionIndex]?.pageNumbering?.format);
			if (label !== undefined) references.set(name, label);
			continue;
		}
		const page =
			(target.offset !== undefined ? pageOf(target.paragraphId, target.offset) : undefined) ??
			pageOf(target.paragraphId);
		if (page === undefined) continue;
		references.set(name, labels[page]!);
		located.set(name, {
			page,
			order: order.get(target.paragraphId) ?? -1,
			offset: target.offset ?? 0,
			label: labels[page]!,
		});
	}
	for (const paragraph of paragraphs)
		for (const field of fieldResultSpans(paragraph.runs, { resultless: true })) {
			if (field.locked) continue;
			const reference = pageReference(field.instr);
			if (!reference?.relative) continue;
			const target = located.get(reference.bookmark);
			if (!target) {
				const label = references.get(reference.bookmark);
				if (label !== undefined)
					references.set(
						relativePageReferenceKey(paragraph.id, field.from),
						onPageReferenceText(label, language),
					);
				continue;
			}
			const offset = sourceOffset(paragraph, field.from);
			const page = pageOf(paragraph.id, offset) ?? pageOf(paragraph.id);
			if (page === undefined) continue;
			references.set(
				relativePageReferenceKey(paragraph.id, field.from),
				relativePageReferenceText(
					{ page, order: order.get(paragraph.id) ?? -1, offset },
					target,
					language,
				),
			);
		}
	return {
		labels: references,
		fillStory: storyPageReferences(model, targets, references, language),
	};
}

/**
 * Where each field of the body falls in `result`, for PAGE, NUMPAGES and SECTIONPAGES: the page
 * that holds a paragraph's source offset, its label and number, and the page counts.
 */
export function fieldPageLookup(model: DocumentModel, result: LayoutResult): FieldPageLookup {
	const values = pageNumberValues(model, result.pages);
	const labels = pageNumbers(model, result.pages);
	const counts = sectionPageCounts(result.pages);
	const pageOf = printBlockPages(result);
	return {
		numPages: result.pages.length,
		at(paragraphId, offset) {
			const index = pageOf(paragraphId, offset) ?? pageOf(paragraphId);
			const page = index === undefined ? undefined : result.pages[index];
			if (!page) return undefined;
			return {
				page: labels[index!]!,
				pageNumber: values[index!]!,
				sectionPages: counts.get(page.sectionIndex) ?? 1,
				section: page.sectionIndex + 1,
			};
		},
	};
}

/**
 * Whether `model`'s body holds an unlocked PAGE, NUMPAGES or SECTIONPAGES field: the layout then
 * paginates once more to draw their results, as Word's pagination updates them.
 */
export function hasBodyPageFields(model: DocumentModel): boolean {
	return documentParagraphs(model.blocks).some(
		(paragraph) =>
			paragraph.runs.some((run) => run.field || run.fieldChar) &&
			fieldResultSpans(paragraph.runs, { resultless: true }).some(
				(field) => !field.locked && PAGE_FIELD_NAMES.has(fieldName(field.instr)),
			),
	);
}

/**
 * What the body's page fields show with `pages`, as one string, to see when it settles; without
 * `pages`, the results they were saved with (and a locked field always shows its own).
 */
export function pageFieldTexts(model: DocumentModel, pages?: FieldPageLookup): string {
	const fields = pages && computedFields(model, { pages });
	const texts: string[] = [];
	for (const paragraph of documentParagraphs(model.blocks))
		for (const field of fieldResultSpans(paragraph.runs, { resultless: true }))
			if (PAGE_FIELD_NAMES.has(fieldName(field.instr))) {
				const saved = field.runs.map((index) => paragraph.runs[index]!.text).join('');
				texts.push(
					fields && !field.locked ? (fields.result(field, paragraph)?.text ?? saved) : saved,
				);
			}
	return texts.join('\u0000');
}
