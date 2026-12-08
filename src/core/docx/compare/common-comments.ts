import { openZip } from '../../opc/zip-limits';
import { readCommentParts } from '../comment-parts';
import { documentBlockLists, mapBlockParagraphs } from '../document-paragraphs';
import type { Block, Comment, DocumentModel, Paragraph } from '../model';
import { elements, getW, named, parseReadOnly, WORD_NS, type XmlElement } from '../xml';
import { isAtomicRun } from './tokens';

const MAX_ANCHORS_PER_PARAGRAPH = 256;

/** A payload that can be cloned by the existing text-only comment writer without data loss. */
function plainComment(element: XmlElement): boolean {
	const paragraphs = elements(element);
	return (
		paragraphs.length > 0 &&
		paragraphs.every(
			(paragraph) =>
				named(paragraph, 'p') &&
				elements(paragraph).every((part) => {
					if (named(part, 'pPr'))
						return elements(part).every(
							(style) => named(style, 'pStyle') && getW(style, 'val') === 'CommentText',
						);
					if (!named(part, 'r')) return false;
					const run = elements(part);
					if (run.some((piece) => named(piece, 'annotationRef')))
						return run.every(
							(piece) =>
								named(piece, 'annotationRef') ||
								(named(piece, 'rPr') &&
									elements(piece).every(
										(style) => named(style, 'rStyle') && getW(style, 'val') === 'CommentReference',
									)),
						);
					return run.every((piece) => named(piece, 't'));
				}),
		)
	);
}

async function plainCommentIds(bytes: Uint8Array, model: DocumentModel): Promise<Set<string>> {
	if (!model.comments?.length) return new Set();
	const { comments } = await readCommentParts(await openZip(bytes));
	if (!comments.xml) return new Set();
	const lookup = new Set<string>();
	const repeated = new Set<string>();
	const seen = new Set<string>();
	for (const part of Array.from(
		parseReadOnly(comments.xml).getElementsByTagNameNS(WORD_NS, 'comment'),
	)) {
		const id = getW(part, 'id');
		if (!id) continue;
		if (seen.has(id)) repeated.add(id);
		seen.add(id);
		if (plainComment(part)) lookup.add(id);
	}
	for (const id of repeated) lookup.delete(id);
	for (const comment of model.comments) {
		if (comment.resolved) lookup.delete(comment.id);
		if (comment.parentId) {
			lookup.delete(comment.id);
			lookup.delete(comment.parentId);
		}
	}
	return lookup;
}

function anchorCounts(model: DocumentModel): Map<string, number> {
	const counts = new Map<string, number>();
	for (const blocks of documentBlockLists(model))
		mapBlockParagraphs(blocks, (paragraph) => {
			const ids = new Set(paragraph.runs.flatMap((run) => run.commentIds ?? []));
			for (const id of ids) counts.set(id, (counts.get(id) ?? 0) + 1);
			return paragraph;
		});
	return counts;
}

interface Anchor {
	id: string;
	start: number;
	end: number;
}

function commonText(block: Block | undefined): block is Paragraph {
	return (
		block?.type === 'paragraph' &&
		!block.contentControl &&
		block.runs.every(
			(run) =>
				!isAtomicRun(run) &&
				!run.link &&
				!run.contentControl &&
				!run.field &&
				!run.symbol &&
				!run.symbols &&
				!run.literalSoftHyphens &&
				!run.positionalTab,
		)
	);
}

function anchors(paragraph: Paragraph): Anchor[] {
	const found = new Map<string, Anchor>();
	const disjoint = new Set<string>();
	let start = 0;
	for (const run of paragraph.runs) {
		const end = start + run.text.length;
		for (const id of run.commentIds ?? []) {
			if (end === start) continue;
			const prior = found.get(id);
			if (prior) {
				if (prior.end !== start) disjoint.add(id);
				prior.end = end;
			} else found.set(id, { id, start, end });
		}
		start = end;
	}
	return [...found.values()].filter(({ id }) => !disjoint.has(id));
}

function text(block: Paragraph): string {
	return block.runs.map((run) => run.text).join('');
}

function bodyParagraphCounts(blocks: Block[]): Map<string, number> {
	const counts = new Map<string, number>();
	for (const block of blocks)
		if (commonText(block)) {
			const value = text(block);
			counts.set(value, (counts.get(value) ?? 0) + 1);
		}
	return counts;
}

function stamp(anchor: Anchor, value: Comment): string {
	return JSON.stringify([anchor.start, anchor.end, value.author, value.initials ?? '', value.text]);
}

/** Insert only range boundaries necessary for the retained old comments; nothing becomes a revision. */
function annotate(block: Paragraph, added: Anchor[]): Paragraph {
	const cuts = Array.from(new Set(added.flatMap(({ start, end }) => [start, end]))).sort(
		(a, b) => a - b,
	);
	let start = 0;
	let cut = 0;
	const runs = block.runs.flatMap((run) => {
		const end = start + run.text.length;
		if (start === end) return [run];
		const pieces = [];
		let head = start;
		while (head < end) {
			while (cut < cuts.length && cuts[cut]! <= head) cut++;
			const tail = Math.min(cuts[cut] ?? end, end);
			const covering = added.filter((range) => range.start <= head && range.end >= tail);
			pieces.push({
				...run,
				text: run.text.slice(head - start, tail - start),
				...(covering.length && {
					commentIds: [...covering.map(({ id }) => id), ...(run.commentIds ?? [])],
				}),
			});
			head = tail;
		}
		start = end;
		return pieces;
	});
	return { ...block, runs };
}

/** Word unions simple independent comments at stable anchors, outside text Accept/Reject. */
export async function prepareCommonComments(
	original: Uint8Array,
	revised: Uint8Array,
	before: DocumentModel,
	after: DocumentModel,
) {
	const left = new Map((before.comments ?? []).map((value) => [value.id, value]));
	const right = new Map((after.comments ?? []).map((value) => [value.id, value]));
	const result = new Map<number, Anchor[]>();
	const handledBefore = new Set<string>();
	const handledAfter = new Set<string>();
	const handledParagraphs = new Set<string>();
	if (left.size || right.size) {
		const [plainBefore, plainAfter] = await Promise.all([
			plainCommentIds(original, before),
			plainCommentIds(revised, after),
		]);
		const beforeCounts = anchorCounts(before);
		const afterCounts = anchorCounts(after);
		const beforeText = bodyParagraphCounts(before.blocks);
		const afterText = bodyParagraphCounts(after.blocks);
		for (const [index, a] of before.blocks.entries()) {
			const b = after.blocks[index];
			if (!commonText(a) || !commonText(b)) continue;
			const value = text(a);
			if (value !== text(b) || beforeText.get(value) !== 1 || afterText.get(value) !== 1) continue;
			const aAnchors = anchors(a);
			const bAnchors = anchors(b);
			if (aAnchors.length + bAnchors.length > MAX_ANCHORS_PER_PARAGRAPH) continue;
			const unchanged = new Map<string, number>();
			for (const item of bAnchors) {
				const comment = right.get(item.id);
				if (!comment || !plainAfter.has(item.id) || afterCounts.get(item.id) !== 1) continue;
				handledAfter.add(item.id);
				handledParagraphs.add(b.id);
				const key = stamp(item, comment);
				unchanged.set(key, (unchanged.get(key) ?? 0) + 1);
			}
			const extras: Anchor[] = [];
			for (const item of aAnchors) {
				const comment = left.get(item.id);
				if (!comment || !plainBefore.has(item.id) || beforeCounts.get(item.id) !== 1) continue;
				handledBefore.add(item.id);
				handledParagraphs.add(b.id);
				const key = stamp(item, comment);
				const matches = unchanged.get(key) ?? 0;
				if (matches > 0) unchanged.set(key, matches - 1);
				else extras.push(item);
			}
			if (extras.length) result.set(index, extras);
		}
	}
	return {
		complete: (whole: ReadonlySet<string>) =>
			handledBefore.size === left.size &&
			handledAfter.size === right.size &&
			![...whole].some((id) => handledParagraphs.has(id)),
		apply(importAnchor: (id: string) => string | undefined, whole: ReadonlySet<string>): Block[] {
			if (!result.size) return after.blocks;
			return after.blocks.map((block, index) => {
				const needed = result.get(index);
				if (!needed || block.type !== 'paragraph' || whole.has(block.id)) return block;
				const added = needed.flatMap((range) => {
					const id = importAnchor(range.id);
					return id === undefined ? [] : [{ ...range, id }];
				});
				return added.length ? annotate(block, added) : block;
			});
		},
	};
}
