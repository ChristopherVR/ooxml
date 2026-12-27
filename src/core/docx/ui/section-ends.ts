// A section ends with the mark of its last paragraph, so the break goes with the end of that
// paragraph: Enter in it, or paragraphs pasted into it, leave the break behind the last part, and a
// paragraph joined to it from before gets the break. The document names the paragraph by its id.
import type { Node } from 'prosemirror-model';
import { Mapping, type StepMap } from 'prosemirror-transform';
import { parseLayout } from './section-part-data';

/** Where the paragraphs of `before` that end a section are in `doc`, which `maps` lead to. */
export function sectionEndsAfter(
	before: Node,
	doc: Node,
	maps: readonly StepMap[],
): Map<number, string> {
	const places = new Map<number, string>();
	// The last section ends with the document.
	const sections = parseLayout(before.attrs.sections)?.slice(0, -1) ?? [];
	if (!sections.length || before.attrs.sections !== doc.attrs.sections) return places;
	const ends = new Set(sections.map(({ endsAtBlockId }) => endsAtBlockId));
	const mapping = new Mapping([...maps]);
	before.forEach((node, pos) => {
		const id = String(node.attrs.id);
		if (node.type.name !== 'paragraph' || !ends.has(id)) return;
		const end = mapping.mapResult(pos + node.nodeSize - 1, 1);
		// The mark was deleted, or the whole paragraph moved: nobody can tell where it is.
		if (end.deletedAfter) return;
		const $end = doc.resolve(end.pos);
		if ($end.depth === 1 && $end.parent.type === node.type && $end.pos === $end.end())
			places.set($end.before(), id);
	});
	return places;
}
