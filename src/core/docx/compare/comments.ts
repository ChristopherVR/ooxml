import type { Comment, DocumentModel } from '../model';
import { documentBlockLists, mapBlockParagraphs } from '../document-paragraphs';
import type { CommentContent } from './comment-content';

/** Where each comment is anchored in a model: its paragraph ranges, as one string. */
function commentRanges(model: DocumentModel): Map<string, string> {
	const ranges = new Map<string, [string, number, number][]>();
	for (const blocks of documentBlockLists(model))
		mapBlockParagraphs(blocks, (paragraph) => {
			let offset = 0;
			for (const run of paragraph.runs) {
				const end = offset + run.text.length;
				for (const id of run.commentIds ?? []) {
					const list = ranges.get(id) ?? [];
					const last = list.at(-1);
					if (last && last[0] === paragraph.id && last[2] === offset) last[2] = end;
					else list.push([paragraph.id, offset, end]);
					ranges.set(id, list);
				}
				offset = end;
			}
			return paragraph;
		});
	return new Map([...ranges].map(([id, list]) => [id, JSON.stringify(list)]));
}

/** A comment thread as Word compares it: the root and its replies, without dates or ids. */
function threadOf(root: Comment, comments: readonly Comment[]): string {
	const entry = (comment: Comment) => [
		comment.author,
		comment.initials ?? '',
		comment.text,
		Boolean(comment.resolved),
	];
	return JSON.stringify([
		entry(root),
		...comments.filter((comment) => comment.parentId === root.id).map(entry),
	]);
}

/**
 * The comments two reviewed copies share: the same author, date and text, a reply only within a
 * shared thread. Repeated comments pair in order.
 */
export function sharedComments(
	before: readonly Comment[] = [],
	after: readonly Comment[] = [],
): Map<string, string> {
	const shared = new Map<string, string>();
	const keyOf = (comment: Comment, parent: string | undefined) =>
		JSON.stringify([comment.author, comment.initials, comment.date, comment.text, parent]);
	const available = new Map<string, string[]>();
	for (const comment of after) {
		const key = keyOf(comment, comment.parentId);
		const ids = available.get(key);
		if (ids) ids.push(comment.id);
		else available.set(key, [comment.id]);
	}
	// Threads first, so a reply can name the revised comment it answers.
	const ordered = [
		...before.filter((comment) => !comment.parentId),
		...before.filter((comment) => comment.parentId),
	];
	for (const comment of ordered) {
		const parent = comment.parentId && shared.get(comment.parentId);
		if (comment.parentId && !parent) continue;
		const twin = available.get(keyOf(comment, parent || undefined))?.shift();
		if (twin !== undefined) shared.set(comment.id, twin);
	}
	return shared;
}

/** Source comment IDs are local to the original package, as are reply parents. */
export function planImportedComments(
	before: DocumentModel,
	after: DocumentModel,
	content: ReadonlyMap<string, CommentContent> = new Map(),
	/** Comments both copies have, original id to revised id: shown once, as the revised one. */
	shared: ReadonlyMap<string, string> = new Map(),
) {
	const originals = new Map((before.comments ?? []).map((comment) => [comment.id, comment]));
	const occupied = new Set((after.comments ?? []).map((comment) => comment.id));
	const preserved = new Map<string, Comment>();
	const complete = new Set<string>();
	const children = new Map<string, string[]>();
	for (const comment of originals.values()) {
		if (!comment.parentId) continue;
		const siblings = children.get(comment.parentId);
		if (siblings) siblings.push(comment.id);
		else children.set(comment.parentId, [comment.id]);
	}
	let next = 0;
	function allocate(id: string): string | undefined {
		const twin = shared.get(id);
		if (twin !== undefined) return twin;
		const existing = preserved.get(id);
		if (existing) return existing.id;
		const source = originals.get(id);
		if (!source) return undefined;
		while (occupied.has(String(next))) next++;
		const issued = String(next++);
		occupied.add(issued);
		const body = content.get(id);
		preserved.set(id, {
			...source,
			id: issued,
			...(body && !body.related && { contentXml: body.xml }),
			...(body?.relationships && !body.related && { contentRelationships: body.relationships }),
		});
		return issued;
	}

	/** If the original anchor survives as deleted text, bring its thread with remapped IDs. */
	function importAnchor(id: string): string | undefined {
		const renamed = allocate(id);
		if (!renamed || complete.has(id)) return renamed;
		const queue = [id];
		const seen = new Set<string>();
		for (let index = 0; index < queue.length; index++) {
			const current = queue[index]!;
			if (seen.has(current)) continue;
			seen.add(current);
			complete.add(current);
			const comment = originals.get(current);
			const added = allocate(current);
			if (!comment || !added) continue;
			if (shared.has(current)) {
				// The revised thread stands for it; only the replies the original added are brought.
				if (comment.parentId && !seen.has(comment.parentId)) queue.push(comment.parentId);
			} else if (comment.parentId && current !== comment.parentId) {
				const parent = allocate(comment.parentId);
				if (parent) {
					preserved.get(current)!.parentId = parent;
					if (!seen.has(comment.parentId)) queue.push(comment.parentId);
				} else delete preserved.get(current)!.parentId;
			} else delete preserved.get(current)!.parentId;
			for (const child of children.get(current) ?? []) queue.push(child);
		}
		return renamed;
	}
	return {
		importAnchor,
		/** Original ids whose comment the result shows, by the id it has there. */
		imported: () =>
			new Map([
				...[...shared].map(([id, twin]) => [twin, id] as const),
				...[...preserved].map(([id, comment]) => [comment.id, id] as const),
			]),
		/**
		 * The result's comments: the revised document's and the original's that are anchored in
		 * `model`, less the original threads repeated unchanged at the same text (`dropped`).
		 */
		comments(model: DocumentModel): { comments: Comment[] | undefined; dropped: Set<string> } {
			const dropped = new Set<string>();
			if (!preserved.size) return { comments: after.comments, dropped };
			const imported = new Map([...preserved.values()].map((comment) => [comment.id, comment]));
			const anchored = new Set<string>();
			for (const blocks of documentBlockLists(model))
				mapBlockParagraphs(blocks, (paragraph) => {
					for (const run of paragraph.runs)
						for (const id of run.commentIds ?? []) if (imported.has(id)) anchored.add(id);
					return paragraph;
				});
			const replies = new Map<string, string[]>();
			for (const comment of imported.values())
				if (comment.parentId) {
					const siblings = replies.get(comment.parentId);
					if (siblings) siblings.push(comment.id);
					else replies.set(comment.parentId, [comment.id]);
				}
			// Keep the linked replies and ancestors of actual anchors, not candidates discarded
			// when a non-restructurable table was compared as a replacement.
			for (const id of anchored) {
				const parent = imported.get(id)?.parentId;
				if (parent) anchored.add(parent);
				for (const reply of replies.get(id) ?? []) anchored.add(reply);
			}
			const kept = [...imported.values()].filter((comment) => anchored.has(comment.id));
			const ranges = commentRanges(model);
			const revised = after.comments ?? [];
			const used = new Set<string>();
			for (const comment of kept) {
				if (comment.parentId) continue;
				const thread = threadOf(comment, kept);
				const match = revised.find(
					(other) =>
						!other.parentId &&
						!used.has(other.id) &&
						ranges.get(other.id) === ranges.get(comment.id) &&
						threadOf(other, revised) === thread,
				);
				if (!match) continue;
				used.add(match.id);
				dropped.add(comment.id);
				for (const reply of kept) if (reply.parentId === comment.id) dropped.add(reply.id);
			}
			return {
				comments: [...revised, ...kept.filter((comment) => !dropped.has(comment.id))],
				dropped,
			};
		},
	};
}

type CommentPlan = ReturnType<typeof planImportedComments>;

/**
 * Puts the result's comments into `result` (dropping the anchors of original threads it repeats)
 * and tells whether every comment of the original is shown with its own body.
 */
export function finishComments(
	result: DocumentModel,
	plan: CommentPlan,
	original: DocumentModel,
	content: ReadonlyMap<string, CommentContent>,
): boolean {
	const { comments, dropped } = plan.comments(result);
	const replies = new Set(
		(comments ?? []).flatMap((comment) => (comment.parentId ? [comment.id] : [])),
	);
	for (const blocks of documentBlockLists(result))
		mapBlockParagraphs(blocks, (paragraph) => {
			for (const run of paragraph.runs) {
				if (!run.commentIds) continue;
				// Replies first: their ranges then close after their parent's, which Word needs to
				// keep a reply in its thread.
				const ids = run.commentIds
					.filter((id) => !dropped.has(id))
					.sort((x, y) => Number(replies.has(y)) - Number(replies.has(x)));
				if (ids.length) run.commentIds = ids;
				else delete run.commentIds;
			}
			return paragraph;
		});
	if (comments) result.comments = comments;
	const shown = new Set([...(comments ?? []).map((comment) => comment.id), ...dropped]);
	const issued = new Map([...plan.imported()].map(([id, source]) => [source, id]));
	return (original.comments ?? []).every((comment) => {
		const id = issued.get(comment.id);
		return id !== undefined && shown.has(id) && !content.get(comment.id)?.related;
	});
}
