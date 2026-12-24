// What one version changed that is not the user's own: the difference between the document as the
// user's editor stored it and the version, both read from a file. The open document itself would not
// do: reading a file back can give a value another form, which nobody changed.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Transform } from 'prosemirror-transform';
import { pairNodes } from './blocks';
import { nodeKey, type Change, type Look, type Range, type Received } from './others';
import { changeTo } from './steps';

/** Not an edit by anybody (ids, list numbers), or taken back entry by entry (`ListAttrStep`). */
const NOT_KEPT = new Set<string>([
	'sections',
	'sectionParts',
	'noteParts',
	'commentThreads',
	'id',
	'sourceCellKey',
	'continueKeys',
	'copiedFrom',
	'listLabelText',
	'listSuffix',
	'listIndentLeftTwips',
	'listHangingTwips',
	'listFirstLineTwips',
]);

/** From `mine`, the document as this user has it, to `next`, the version now shown. */
export function receivedIn(mine: ProseMirrorNode, next: ProseMirrorNode): Received {
	const tr = new Transform(mine);
	const looks: Look[] = [];
	const nodes = new Map<string, Map<string, Change>>();
	changeTo(tr, next, pairNodes(mine, next), {
		mark(from, to, type, before, after) {
			if (to > from) looks.push({ from, to, type, before, after });
		},
		attribute(node, name, before, after) {
			const key = NOT_KEPT.has(name) ? undefined : nodeKey(node);
			if (!key) return;
			const changes = nodes.get(key) ?? new Map<string, Change>();
			nodes.set(key, changes.set(name, { before, after }));
		},
	});
	const written: Range[] = [];
	const { maps } = tr.mapping;
	maps.forEach((map, index) =>
		map.forEach((_from, _to, start, end) => {
			if (end <= start) return;
			const rest = tr.mapping.slice(index + 1);
			written.push({ from: rest.map(start, 1), to: rest.map(end, -1) });
		}),
	);
	return { written, looks, nodes };
}
