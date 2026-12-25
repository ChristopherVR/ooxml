import type { ProofingProviders } from 'ooxml-core/embedding';
import type { VisioEdit, VisioPage, VisioShape } from 'ooxml-core/visio';
import { visioTextSource } from 'ooxml-core/visio/ui';
import {
	openSpelling,
	openThesaurus,
	openTranslate,
	type ProofingSource,
	type SpellingDocument,
	type SpellingSpot,
} from '../proofing';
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

/** The selection of the text being edited, or all of its text, for Translate. */
function editedTranslateSource({ shape, text }: ThesaurusTarget): ProofingSource | undefined {
	const at = text?.selection;
	if (!text || at?.shapeId !== shape.id) return undefined;
	const { input } = text;
	const { value } = input;
	const range =
		at.end > at.start
			? { text: value.slice(at.start, at.end), start: at.start, end: at.end }
			: { text: value, start: 0, end: value.length };
	if (!range.text.trim()) return { text: '' };
	return {
		text: range.text.trim(),
		replace(translated) {
			if (text.selection?.shapeId !== shape.id || input.value !== value) return false;
			const from = range.start + range.text.length - range.text.trimStart().length;
			const to = range.end - range.text.length + range.text.trimEnd().length;
			input.setRangeText(translated, from, to, 'end');
			input.dispatchEvent(new Event('input', { bubbles: true }));
			return true;
		},
	};
}

/** The shape's plain text for Translate (replaces the full non-field text when there are no fields). */
function shapeTranslateSource({
	controller,
	shape,
	pageId,
	edit,
}: ThesaurusTarget): ProofingSource {
	const { fields = [], plainText } = shape.text;
	if (!plainText.trim()) return { text: '' };
	const generation = controller.documentGeneration;
	return {
		text: plainText.trim(),
		...(fields.length === 0
			? {
					replace(translated: string) {
						const { state } = controller;
						if (
							controller.destroyed ||
							controller.documentGeneration !== generation ||
							!canEditDiagram(state) ||
							state.edit.busy
						)
							return false;
						edit(
							() =>
								controller.applyEdits([
									{
										type: 'replace-plain-text',
										pageId,
										shapeId: shape.id,
										text: translated,
									},
								]),
							'Translated the text.',
						);
						return true;
					},
				}
			: {}),
	};
}

/** Review > Translate with the host's provider; loaded when the command first runs. */
export function openVisioTranslate(target: ThesaurusTarget): void {
	openTranslate(
		{ providers: target.providers, locale: target.locale, host: target.root },
		editedTranslateSource(target) ?? shapeTranslateSource(target),
	);
}

export interface VisioSpellingTarget {
	readonly root: ShadowRoot;
	readonly controller: ViewerController;
	readonly providers: ProofingProviders;
	readonly locale: string;
	readonly pageId: string;
	readonly edit: (run: () => Promise<void>, success: string) => void;
}

const FIELD_GAP = '\uFFFC';

function collectTextShapes(page: VisioPage, selectedId?: string): VisioShape[] {
	const shapes: VisioShape[] = [];
	const visit = (items: readonly VisioShape[]) => {
		for (const item of items) {
			if (item.text.plainText.trim() && !item.hidden) shapes.push(item);
			visit(item.children);
		}
	};
	visit(page.shapes);
	const index = selectedId ? shapes.findIndex((item) => item.id === selectedId) : -1;
	return index > 0 ? [...shapes.slice(index), ...shapes.slice(0, index)] : shapes;
}

function findShape(shapes: readonly VisioShape[], id: string): VisioShape | undefined {
	for (const item of shapes) {
		if (item.id === id) return item;
		const nested = findShape(item.children, id);
		if (nested) return nested;
	}
	return undefined;
}

function maskedText(shape: VisioShape): string {
	const { plainText, fields = [] } = shape.text;
	if (!fields.length) return plainText;
	const chars = [...plainText];
	for (const field of fields) {
		for (let i = Math.max(0, field.start); i < Math.min(chars.length, field.end); i++) {
			chars[i] = FIELD_GAP;
		}
	}
	return chars.join('');
}

/** Review > Spelling with the host's provider across the current page's shapes. */
export function openVisioSpelling(target: VisioSpellingTarget): void {
	const { controller, pageId } = target;
	const page = controller.state.document?.pages.find((item) => item.id === pageId);
	if (!page) return;
	const shapeIds = collectTextShapes(page, controller.state.selectedShape?.id).map((s) => s.id);
	const currentShape = (piece: number): VisioShape | undefined => {
		const id = shapeIds[piece];
		const livePage = controller.state.document?.pages.find((item) => item.id === pageId);
		return id && livePage ? findShape(livePage.shapes, id) : undefined;
	};
	const document: SpellingDocument = {
		get size() {
			return shapeIds.length;
		},
		get canEdit() {
			return canEditDiagram(controller.state);
		},
		text(piece) {
			const shape = currentShape(piece);
			return shape ? maskedText(shape) : undefined;
		},
		reveal(spot) {
			const shape = currentShape(spot.piece);
			if (shape) controller.selectShape({ id: shape.id, name: shape.name, pageId });
		},
		replace(spots: readonly SpellingSpot[], value: string) {
			const { state } = controller;
			if (controller.destroyed || !canEditDiagram(state) || state.edit.busy) return false;
			const byPiece = new Map<number, SpellingSpot[]>();
			for (const spot of spots) {
				const list = byPiece.get(spot.piece);
				if (list) list.push(spot);
				else byPiece.set(spot.piece, [spot]);
			}
			const commands: VisioEdit[] = [];
			for (const [piece, list] of byPiece) {
				const shape = currentShape(piece);
				if (!shape) return false;
				const plain = maskedText(shape);
				for (const spot of list) {
					if (plain.slice(spot.start, spot.end) !== spot.word) return false;
				}
				const { source, toSource } = visioTextSource(shape.text);
				commands.push({
					type: 'replace-text-ranges',
					pageId,
					shapeId: shape.id,
					expectedText: source,
					ranges: [...list]
						.sort((a, b) => a.start - b.start)
						.map((spot) => ({
							start: toSource(spot.start),
							end: toSource(spot.end),
							text: value,
						})),
				});
			}
			if (!commands.length) return false;
			target.edit(() => controller.applyEdits(commands), 'Replaced the word.');
			return true;
		},
	};
	openSpelling({ providers: target.providers, locale: target.locale, host: target.root }, document);
}
