import type { Comment, DocumentModel } from '../model';
import { documentBlockLists, mapBlockParagraphs } from '../document-paragraphs';

/** Source comment IDs are local to the original package, as are reply parents. */
export function planImportedComments(before: DocumentModel, after: DocumentModel) {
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
		const existing = preserved.get(id);
		if (existing) return existing.id;
		const source = originals.get(id);
		if (!source) return undefined;
		while (occupied.has(String(next))) next++;
		const issued = String(next++);
		occupied.add(issued);
		preserved.set(id, { ...source, id: issued });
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
			if (comment.parentId && current !== comment.parentId) {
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
		comments(model: DocumentModel) {
			if (!preserved.size) return after.comments;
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
			return [
				...(after.comments ?? []),
				...[...imported].flatMap(([id, comment]) => (anchored.has(id) ? [comment] : [])),
			];
		},
	};
}
