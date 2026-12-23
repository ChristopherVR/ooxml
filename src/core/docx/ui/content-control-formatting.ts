// The run formatting `contentLockAllowsFormatting` lets into content-locked controls.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { AddMarkStep, AttrStep, RemoveMarkStep, type Step } from 'prosemirror-transform';
import { DIRECT_RUN_PROPERTY_KEYS } from '../run-formatting';
import { RUN_FORMAT_MARKS } from './inline-formatting';
import { inlineRunProperties, RUN_PROPERTY_ATTRIBUTES } from './inline-run-properties';
import { jsonOf } from './json-values';

const FORMAT_KEYS = new Set<string>(DIRECT_RUN_PROPERTY_KEYS);

/** Hidden text (`w:vanish`) as a node holds it: an atom's run properties or a text's mark. */
function hiddenOf(node: ProseMirrorNode | null | undefined): string {
	if (!node?.isInline) return 'null';
	const props = node.marks.find((mark) => mark.type.name === 'runProperties')?.attrs.props as
		| { vanish?: unknown }
		| null
		| undefined;
	return jsonOf(inlineRunProperties(node).vanish ?? props?.vanish ?? null) ?? '';
}

/** Whether every inline node of `from`..`to` in `doc` is as hidden as the text at its start in `other`. */
function sameHidden(doc: ProseMirrorNode, other: ProseMirrorNode, from: number, to: number) {
	let same = true;
	doc.nodesBetween(from, to, (node, pos) => {
		if (node.isInline) same &&= hiddenOf(node) === hiddenOf(other.nodeAt(Math.max(pos, from)));
		return same;
	});
	return same;
}

/** The keys Track Changes records a formatting change in (`trackRunFormatting`). */
const FORMAT_REVISION_KEYS = new Set(['formatRevision', 'revision']);
const formatChangeOrNone = (value: unknown): boolean =>
	value === undefined || (value as { kind?: unknown } | null)?.kind === 'formatChange';

/**
 * Whether an inline atom's `format` attribute changes only run formatting properties, and the
 * record of a tracked formatting change (none of another revision kind).
 */
function formatKeysOnly(node: ProseMirrorNode, value: unknown): boolean {
	const parse = (format: unknown): Record<string, unknown> =>
		typeof format === 'string' ? JSON.parse(format) : {};
	const [old, next] = [parse(node.attrs.format), parse(value)];
	return [...new Set([...Object.keys(old), ...Object.keys(next)])].every(
		(key) =>
			FORMAT_KEYS.has(key) ||
			jsonOf(old[key]) === jsonOf(next[key]) ||
			(FORMAT_REVISION_KEYS.has(key) &&
				formatChangeOrNone(old[key]) &&
				formatChangeOrNone(next[key])),
	);
}

/**
 * Whether `step` (from `before` to `after`) only changes run formatting: a run formatting mark
 * added or removed, or an inline atom's formatting attributes (a field character, a note
 * reference, a picture), whose control stays. Hidden text is not formatting here: a locked value
 * must not be made to disappear, so a step that hides or shows text does not qualify.
 */
export function changesFormattingOnly(
	step: Step,
	before: ProseMirrorNode,
	after: ProseMirrorNode,
): boolean {
	if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
		if (!RUN_FORMAT_MARKS.has(step.mark.type.name)) return false;
		const { from, to } = step;
		return sameHidden(before, after, from, to) && sameHidden(after, before, from, to);
	}
	if (!(step instanceof AttrStep)) return false;
	const node = before.nodeAt(step.pos);
	if (!node?.isInline || node.isText) return false;
	const formats =
		RUN_PROPERTY_ATTRIBUTES.has(step.attr) ||
		(step.attr === 'format' && formatKeysOnly(node, step.value));
	return formats && hiddenOf(node) === hiddenOf(after.nodeAt(step.pos));
}
