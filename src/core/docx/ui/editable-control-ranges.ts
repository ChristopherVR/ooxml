// Where a reader can type inside content controls, for the editable-control highlight. DOM-free.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { isContentControlLocked } from '../content-control-model';
import { everyControlSpan } from './content-control-spans';

/**
 * The ranges, in document order and not overlapping, held by content controls whose content can be
 * edited (no lock, or `sdtLocked`), less what any `contentLocked` or `sdtContentLocked` control
 * holds: a locked control inside an open one, or an open one inside a locked one, is not editable.
 */
export function editableControlRanges(doc: ProseMirrorNode): { from: number; to: number }[] {
	const spans = everyControlSpan(doc);
	const locked = spans.filter((span) => isContentControlLocked(span.control, 'content'));
	const open = spans
		.filter((span) => !isContentControlLocked(span.control, 'content'))
		.sort((a, b) => a.from - b.from);
	const ranges: { from: number; to: number }[] = [];
	for (const { from, to } of open) {
		const last = ranges.at(-1);
		if (last && from <= last.to) last.to = Math.max(last.to, to);
		else ranges.push({ from, to });
	}
	return ranges.flatMap((range) =>
		locked.reduce(
			(parts, lock) =>
				parts.flatMap((part) =>
					lock.to <= part.from || lock.from >= part.to
						? [part]
						: [
								...(lock.from > part.from ? [{ from: part.from, to: lock.from }] : []),
								...(lock.to < part.to ? [{ from: lock.to, to: part.to }] : []),
							],
				),
			[range],
		),
	);
}
