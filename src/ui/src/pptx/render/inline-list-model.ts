import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { inlineListBodyText } from './inline-list-body';
import type { InlineListReadResult, InlineTextEditSnapshot } from './inline-list-types';

export type InlineListModelChange =
	| { kind: 'current' }
	| { kind: 'retire' }
	| { kind: 'format'; snapshot: InlineTextEditSnapshot };

/** Observe existing model transactions; this does not create or manage history. */
export function createInlineListModelObserver(element: PptxElement) {
	const initial = hasTextProperties(element) ? element : undefined;
	let body = initial?.textSegments
		? inlineListBodyText(initial.textSegments)
		: (initial?.text ?? '');
	let segments = JSON.stringify(initial?.textSegments);
	return {
		/** Call after supported explicit DOM formatting and before its model transaction. */
		expect(snapshot: InlineTextEditSnapshot): void {
			if (snapshot.elementId === element.id && snapshot.textSegments) {
				body = snapshot.text;
				segments = JSON.stringify(snapshot.textSegments);
			}
		},
		/** Call on model updates and before pending save; failed format must retire the session. */
		check(model: PptxElement | undefined, read: InlineListReadResult): InlineListModelChange {
			if (!model || model.id !== element.id || !hasTextProperties(model)) {
				return { kind: 'retire' };
			}
			const nextBody = model.textSegments
				? inlineListBodyText(model.textSegments)
				: (model.text ?? '');
			const nextSegments = JSON.stringify(model.textSegments);
			// A format on the whole box writes its text style too. With the runs as expected there is
			// nothing to draw, and typing since then is not a reason to end the edit.
			if (body === nextBody && segments === nextSegments) {
				return { kind: 'current' };
			}
			body = nextBody;
			segments = nextSegments;
			if (read.kind !== 'supported' || read.snapshot.text !== nextBody || !model.textSegments) {
				return { kind: 'retire' };
			}
			return {
				kind: 'format',
				snapshot: { elementId: model.id, text: nextBody, textSegments: model.textSegments },
			};
		},
	};
}
