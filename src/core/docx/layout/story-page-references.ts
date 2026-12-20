import { documentParagraphs } from '../cell-blocks';
import { mapStoryFields, paragraphWithResults, type FieldEvaluator } from '../field-result-spans';
import type { Block, DocumentModel, Paragraph } from '../model';
import { formatNoteNumber } from '../notes';
import { sourceOffset } from '../page-field-result';
import {
	onPageReferenceText,
	pageReference,
	relativePageReferenceText,
} from '../page-reference-field';
import type { PageReferenceTarget } from './page-references';

// Word 16 orders its six stories this way for "above" and "below", even when
// the first-page header appears before a default header on the printed pages.
const STORY_ORDER = [
	['headers', 'even'],
	['headers', 'default'],
	['footers', 'even'],
	['footers', 'default'],
	['headers', 'first'],
	['footers', 'first'],
] as const;

/** A text box uses its original section's first page. Other body references to a
 * linked part use the number format of the last section sharing it. */
export interface StorySections {
	first: number;
	last: number;
}

export function storyParagraphs(model: DocumentModel): Map<Paragraph, StorySections> {
	const parts = new Map<Block[], StorySections>();
	const linked: Block[][] = [];
	for (const [index, section] of (model.sections ?? []).entries()) {
		for (const [slot, [kind, name]] of STORY_ORDER.entries()) {
			const blocks = section[kind]?.[name]?.blocks ?? linked[slot];
			if (!blocks) continue;
			linked[slot] = blocks;
			const sections = parts.get(blocks);
			if (sections) sections.last = index;
			else parts.set(blocks, { first: index, last: index });
		}
	}
	const result = new Map<Paragraph, StorySections>();
	for (const [blocks, sections] of parts)
		for (const paragraph of documentParagraphs(blocks)) result.set(paragraph, sections);
	return result;
}

/** Populate a story for a page of the given section number format. */
export type StoryPageReferences = (blocks: Block[], format: string | undefined) => Block[];

export function storyPageReferences(
	model: DocumentModel,
	targets: ReadonlyMap<string, PageReferenceTarget>,
	labels: ReadonlyMap<string, string>,
	language?: string,
): StoryPageReferences {
	const cache = new WeakMap<Block[], Map<string, Block[]>>();
	let order: Map<string, number> | undefined;
	return (blocks, format) => {
		if (!labels.size) return blocks;
		const one = formatNoteNumber(1, format);
		let formats = cache.get(blocks);
		if (!formats) cache.set(blocks, (formats = new Map()));
		const cached = formats.get(one);
		if (cached) return cached;
		const evaluate: FieldEvaluator = (field, paragraph) => {
			const reference = pageReference(field.instr);
			if (!reference) return undefined;
			const label = labels.get(reference.bookmark);
			if (label === undefined) return undefined;
			const target = targets.get(reference.bookmark);
			if (!target?.story || target.story.textBox)
				return { text: reference.relative ? onPageReferenceText(label, language) : label };
			// A repeating story refers to another header or footer using one in its current
			// section's format. A text box names that page, even on the first page.
			if (!reference.relative) return { text: one };
			order ??= new Map([...storyParagraphs(model).keys()].map((p, i) => [p.id, i]));
			const from = order.get(paragraph.id);
			const to = order.get(target.paragraphId);
			if (from === undefined || to === undefined)
				return { text: onPageReferenceText(one, language) };
			return {
				text: relativePageReferenceText(
					{ page: 0, order: from, offset: sourceOffset(paragraph, field.from) },
					{ page: 0, order: to, offset: target.offset ?? 0, label: one },
					language,
				),
			};
		};
		const filled = mapStoryFields(blocks, (paragraph) =>
			paragraphWithResults(paragraph, evaluate, true),
		);
		formats.set(one, filled);
		return filled;
	};
}
