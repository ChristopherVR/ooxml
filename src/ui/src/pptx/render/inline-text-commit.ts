import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { reconcileInlineListSnapshot } from './inline-list-reconcile';
import type { InlineTextEditSnapshot } from './inline-list-types';
import { changedIndents, remapTextBody } from './remap-text-indents';

/** The runs to compare: the editor may list the properties of one in another order. */
const runsKey = (runs: unknown): string =>
	JSON.stringify(runs, (_key, value: unknown) =>
		value && typeof value === 'object' && !Array.isArray(value)
			? Object.fromEntries(Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1)))
			: value,
	);

/**
 * Reconcile a committed plain-text edit with an element's existing rich runs.
 *
 * Editor surfaces expose plain text, but the model still owns per-run styles,
 * bullets, fields and paragraph properties. An unchanged blur is not an edit;
 * a changed value is remapped onto the authored segments instead of flattening
 * them.
 */
export function buildInlineTextCommitPatch(
	element: PptxElement | undefined,
	text: string,
	snapshot?: InlineTextEditSnapshot,
): Partial<PptxElement> | undefined {
	if (!element || !hasTextProperties(element)) {
		return undefined;
	}
	const currentSnapshot =
		snapshot?.elementId === element.id && snapshot.textSegments
			? reconcileInlineListSnapshot(snapshot, text)
			: undefined;
	if (currentSnapshot?.textSegments) {
		// List semantics can change without changing the authored body. Conversely,
		// excluding display-only markers must not make an untouched blur dirty.
		const { textSegments, paragraphIndents } = currentSnapshot;
		const isSameText = runsKey(textSegments) === runsKey(element.textSegments);
		const patch = paragraphIndents
			? { text, textSegments, ...changedIndents(element.paragraphIndents, paragraphIndents) }
			: remapTextBody(element, text, textSegments);
		return isSameText && !('paragraphIndents' in patch)
			? undefined
			: (patch as Partial<PptxElement>);
	}
	const currentText = element.textSegments?.length
		? element.textSegments
				.map((segment) => (segment.isParagraphBreak || segment.isLineBreak ? '\n' : segment.text))
				.join('')
		: (element.text ?? '');
	if (currentText === text) {
		return undefined;
	}
	return remapTextBody(element, text) as Partial<PptxElement>;
}
