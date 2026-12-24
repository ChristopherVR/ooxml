import type { ProofingProviders } from 'ooxml-core/embedding';
import type { VisioShape } from 'ooxml-core/visio';
import { visioTextSource } from 'ooxml-core/visio/ui';
import { openThesaurus, type ProofingSource } from '../proofing';
import { canEditDiagram, type ViewerController } from './controller';
import type { ViewerInlineText } from './viewer-inline-text';

const WORD = /[\p{L}\p{M}][\p{L}\p{M}\p{N}'’-]*/gu;
interface Word {
	text: string;
	start: number;
	end: number;
}
const wordsOf = (text: string): Word[] =>
	[...text.matchAll(WORD)].map((match) => ({
		text: match[0],
		start: match.index,
		end: match.index + match[0].length,
	}));

export interface ThesaurusTarget {
	readonly root: ShadowRoot;
	readonly controller: ViewerController;
	readonly providers: ProofingProviders;
	readonly locale: string;
	/** The one selected shape. */
	readonly shape: VisioShape;
	readonly pageId: string;
	/** The on-shape text editor. */
	readonly text: ViewerInlineText | undefined;
	readonly edit: (run: () => Promise<void>, success: string) => void;
}

/** The selection of the text being edited, or the word at its insertion point. */
function editedSource({ shape, text }: ThesaurusTarget): ProofingSource | undefined {
	const at = text?.selection;
	if (!text || at?.shapeId !== shape.id) return undefined;
	const { input } = text;
	const { value } = input;
	const word =
		at.end > at.start
			? { text: value.slice(at.start, at.end), start: at.start, end: at.end }
			: wordsOf(value).find(({ start, end }) => start <= at.start && end >= at.start);
	if (!word) return { text: '' };
	return {
		text: word.text.trim(),
		replace(synonym) {
			if (text.selection?.shapeId !== shape.id || input.value !== value) return false;
			// The spaces a double click selects with a word stay where they are.
			const from = word.start + word.text.length - word.text.trimStart().length;
			const to = word.end - word.text.length + word.text.trimEnd().length;
			input.setRangeText(synonym, from, to, 'end');
			input.dispatchEvent(new Event('input', { bubbles: true }));
			return true;
		},
	};
}

/** The first word of the shape that is not part of a field, whose text is worked out. */
function shapeSource({ controller, shape, pageId, edit }: ThesaurusTarget): ProofingSource {
	const { fields = [], plainText } = shape.text;
	const word = wordsOf(plainText).find(
		({ start, end }) => !fields.some((field) => start < field.end && end > field.start),
	);
	if (!word) return { text: '' };
	const generation = controller.documentGeneration;
	return {
		text: word.text,
		replace(synonym) {
			const { state } = controller;
			if (
				controller.destroyed ||
				controller.documentGeneration !== generation ||
				!canEditDiagram(state) ||
				state.edit.busy
			)
				return false;
			const { source, toSource } = visioTextSource(shape.text);
			edit(
				() =>
					controller.applyEdits([
						{
							type: 'replace-text-ranges',
							pageId,
							shapeId: shape.id,
							expectedText: source,
							ranges: [{ start: toSource(word.start), end: toSource(word.end), text: synonym }],
						},
					]),
				'Replaced the word.',
			);
			return true;
		},
	};
}

/** Review > Thesaurus with the host's provider; loaded when the command first runs. */
export function openVisioThesaurus(target: ThesaurusTarget): void {
	openThesaurus(
		{ providers: target.providers, locale: target.locale, host: target.root },
		editedSource(target) ?? shapeSource(target),
	);
}
