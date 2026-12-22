import type { PptxElement, PptxTextProperties } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { inlineListBodyText } from './inline-list-body';
import { elementWithDraft } from './inline-list-draft';
import type { InlineListReadResult, InlineTextEditSnapshot } from './inline-list-types';
import { splitParagraphUpdate } from './text-style-scope';

export type InlineListModelChange =
	| { kind: 'current' }
	| { kind: 'retire' }
	| { kind: 'format'; snapshot: InlineTextEditSnapshot };

type ParagraphBody = Pick<PptxTextProperties, 'textStyle' | 'paragraphIndents'>;

/** The paragraph format outside the runs, which an open editor shows too. */
const bodyKeyOf = ({ textStyle, paragraphIndents }: ParagraphBody): string =>
	JSON.stringify([
		Object.entries(splitParagraphUpdate(textStyle ?? {}).paragraph).sort(([a], [b]) =>
			a < b ? -1 : 1,
		),
		paragraphIndents,
	]);

/** Observe existing model transactions; this does not create or manage history. */
export function createInlineListModelObserver(element: PptxElement) {
	const initial = hasTextProperties(element) ? element : undefined;
	let body = initial?.textSegments
		? inlineListBodyText(initial.textSegments)
		: (initial?.text ?? '');
	let segments = JSON.stringify(initial?.textSegments);
	// What the model holds, and what a format just shown is about to write to it.
	let model: ParagraphBody = initial ?? {};
	let expected = bodyKeyOf(model);
	return {
		/** Call after supported explicit DOM formatting and before its model transaction. */
		expect(snapshot: InlineTextEditSnapshot): void {
			// A format of the model's own is not about to change it.
			if (snapshot.elementId === element.id && snapshot.textSegments && !snapshot.isModelFormat) {
				body = snapshot.text;
				segments = JSON.stringify(snapshot.textSegments);
				expected = bodyKeyOf({
					textStyle: 'textStyle' in snapshot ? snapshot.textStyle : model.textStyle,
					paragraphIndents:
						'paragraphIndents' in snapshot ? snapshot.paragraphIndents : model.paragraphIndents,
				});
			}
		},
		/** Call on model updates and before pending save; failed format must retire the session. */
		check(next: PptxElement | undefined, read: InlineListReadResult): InlineListModelChange {
			if (!next || next.id !== element.id || !hasTextProperties(next)) {
				return { kind: 'retire' };
			}
			const nextBody = next.textSegments
				? inlineListBodyText(next.textSegments)
				: (next.text ?? '');
			const nextSegments = JSON.stringify(next.textSegments);
			const nextKey = bodyKeyOf(next);
			const restyled = nextKey !== bodyKeyOf(model) && nextKey !== expected;
			const typed = read.kind === 'supported' ? read.snapshot : undefined;
			// A format on the whole box writes its text style too. With the runs as expected there is
			// nothing to draw, and typing since then is not a reason to end the edit. A paragraph
			// format that came or went without the editor (Undo) is drawn under what was typed.
			if (body === nextBody && segments === nextSegments) {
				if (restyled && !typed?.textSegments) {
					return { kind: 'current' };
				}
				model = next;
				if (!restyled || !typed) {
					return { kind: 'current' };
				}
				expected = nextKey;
				const { elementId, text, textSegments } = typed;
				const draft = elementWithDraft(next, { elementId, text, textSegments });
				return {
					kind: 'format',
					snapshot: {
						elementId,
						text,
						textSegments,
						textStyle: next.textStyle,
						paragraphIndents: draft.paragraphIndents,
						isModelFormat: true,
					},
				};
			}
			body = nextBody;
			segments = nextSegments;
			model = next;
			expected = nextKey;
			if (typed?.text !== nextBody || !next.textSegments) {
				return { kind: 'retire' };
			}
			return {
				kind: 'format',
				snapshot: {
					elementId: next.id,
					text: nextBody,
					textSegments: next.textSegments,
					textStyle: next.textStyle,
					paragraphIndents: next.paragraphIndents,
				},
			};
		},
	};
}
