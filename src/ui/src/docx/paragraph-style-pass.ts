/**
 * The paragraph style decorations of a document, kept so an edit redraws only what it changed.
 *
 * A paragraph's display reads its own attributes and table cell, its list label (counted over the
 * whole document), and its neighbours (contextual spacing and border groups). A full pass reads
 * all of them; `update` takes the top-level blocks an edit replaced, recounts the lists only when
 * the edit could move a counter, and redraws the replaced paragraphs, those whose label changed,
 * and the neighbours either can reach.
 *
 * @module docx/paragraph-style-pass
 */
import { overridesTableStyleFontSizeAndJustification } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Decoration, type DecorationSet } from 'prosemirror-view';
import {
	contextualStyleId,
	resolveParagraphFormatting,
	type ParagraphFormatting,
	type ParagraphListLabel,
} from 'ooxml-core/docx';
import { jsonOf } from 'ooxml-core/docx/ui';
import type { ReviewDisplayMode } from './review-display';
import { displayParagraph } from './review-paragraph-display';
import { AttributeCache } from './decoration-cache';
import { lineLiftPx } from './line-lift';
import { visitStyledParagraphs } from './styled-paragraphs';
import { documentListLabels, movesListCounter } from './paragraph-list-labels';
import { blockRangeEdit, incrementalBlockLimit, type TextblockEdit } from './textblock-edit';
import { createDecorationSet, removeDecorations, withChildLookup } from './decoration-tree';
import {
	firstFrom,
	neighbourDisplay,
	paragraphDecorationAttrs,
	REACH_AFTER,
	REACH_BEFORE,
	type Entry,
	type ParagraphAttrs,
	type PassInputs,
} from './paragraph-style-attrs';

export type { PassInputs } from './paragraph-style-attrs';

export interface ParagraphStylePass {
	readonly doc: ProseMirrorNode;
	readonly set: DecorationSet;
}

interface PassState extends ParagraphStylePass {
	/** Every styled paragraph in document order. */
	readonly entries: Entry[];
	readonly labels: Map<string, ParagraphListLabel>;
	readonly inputs: PassInputs;
}

const idOf = (node: ProseMirrorNode) => String(node.attrs.id);
const sameLabel = (a: ParagraphListLabel | undefined, b: ParagraphListLabel | undefined) =>
	a === b || jsonOf(a) === jsonOf(b);

export class ParagraphStyleRenderer {
	/** Paragraphs whose display reads their content: a list label (its first run) or a section break. */
	contentSensitive = new WeakSet<ProseMirrorNode>();
	readonly #projections = new AttributeCache<ReturnType<typeof displayParagraph>>();
	readonly #attributes = new AttributeCache<ParagraphAttrs>();
	readonly #formatting = new AttributeCache<ParagraphFormatting>();
	readonly #lifts = new AttributeCache<number>();
	#state: PassState | undefined;

	project(node: ProseMirrorNode, mode: ReviewDisplayMode) {
		return this.#projections.resolve(node.attrs, [mode], () => displayParagraph(node, mode));
	}

	/** How far a paragraph's line spacing draws it higher (`line-lift`), by its text's size. */
	#lift(node: ProseMirrorNode, effective: ParagraphFormatting, { model, mode }: PassInputs) {
		return this.#lifts.resolve(
			node,
			[effective, model.paragraphStyles, model.characterStyles],
			() => lineLiftPx(node, effective, model, this.project(node, mode).value.style),
		);
	}

	clear(): void {
		this.#state = undefined;
	}

	/** The list labels of `doc`; section breaks, whose runs the lists read, show their content. */
	#labels(doc: ProseMirrorNode, inputs: PassInputs): Map<string, ParagraphListLabel> {
		return documentListLabels(
			doc,
			inputs,
			(node) => this.project(node, inputs.mode).value,
			(node) => this.contentSensitive.add(node),
		);
	}

	#entry(
		node: ProseMirrorNode,
		pos: number,
		tableParagraph: ParagraphFormatting | undefined,
		inputs: PassInputs,
	): Entry {
		const { model, mode } = inputs;
		const catalog = model.paragraphStyles;
		const effective = this.#formatting.resolve(
			node.attrs,
			[
				catalog,
				JSON.stringify(tableParagraph),
				overridesTableStyleFontSizeAndJustification(model),
				mode,
			],
			() => {
				const paragraph = this.project(node, mode).value;
				return catalog || tableParagraph
					? resolveParagraphFormatting(
							paragraph,
							catalog,
							tableParagraph,
							overridesTableStyleFontSizeAndJustification(model),
						)
					: paragraph;
			},
		);
		const styleId = contextualStyleId(this.project(node, mode).value, catalog);
		return {
			node,
			pos,
			tableParagraph,
			effective,
			lift: this.#lift(node, effective, inputs),
			styleId,
			label: undefined,
			rendered: undefined,
		};
	}

	#entries(doc: ProseMirrorNode, inputs: PassInputs, from?: number, to?: number): Entry[] {
		const entries: Entry[] = [];
		visitStyledParagraphs(
			doc,
			inputs.model,
			(node, pos, tableStyle) =>
				entries.push(this.#entry(node, pos, tableStyle?.paragraph, inputs)),
			from,
			to,
		);
		return entries;
	}

	/**
	 * The display attributes of entries `from` to `to`, reading their neighbours: contextual
	 * spacing compares a paragraph with its adjacent siblings, and a border group's box with the
	 * paragraphs on both sides and the spacing of the next.
	 */
	#render(
		entries: readonly Entry[],
		from: number,
		to: number,
		inputs: PassInputs,
	): ParagraphAttrs[] {
		const { model, mode } = inputs;
		const neighbours = neighbourDisplay(entries, from, to);
		const rendered: ParagraphAttrs[] = [];
		for (let index = from; index < to; index++) {
			const { node, tableParagraph, effective, label } = entries[index]!;
			const { contextual, group, lift } = neighbours[index - from]!;
			if (label || node.attrs.listLabelText != null) this.contentSensitive.add(node);
			const dependencies = [
				model.paragraphStyles,
				JSON.stringify(tableParagraph),
				overridesTableStyleFontSizeAndJustification(model),
				model.characterStyles,
				model.theme,
				mode,
				inputs.measurer,
				jsonOf(label),
				inputs.pictureUrl,
				label ? node.firstChild : undefined,
				contextual.beforeTwips,
				contextual.afterTwips,
				group && JSON.stringify(group.box),
				lift,
			];
			rendered.push(
				this.#attributes.resolve(node.attrs, dependencies, () =>
					paragraphDecorationAttrs(node, this.project(node, mode), {
						effective,
						label,
						contextual,
						box: group?.box,
						lift,
						model,
						mode,
						measurer: inputs.measurer,
						pictureUrl: inputs.pictureUrl,
					}),
				),
			);
		}
		return rendered;
	}

	/** Every paragraph's decoration, from nothing but the caches. */
	full(doc: ProseMirrorNode, inputs: PassInputs): ParagraphStylePass {
		this.contentSensitive = new WeakSet();
		const labels = this.#labels(doc, inputs);
		const entries = this.#entries(doc, inputs);
		for (const entry of entries) entry.label = labels.get(idOf(entry.node));
		const rendered = this.#render(entries, 0, entries.length, inputs);
		const decorations = entries.map((entry, index) => {
			entry.rendered = rendered[index];
			return Decoration.node(entry.pos, entry.pos + entry.node.nodeSize, entry.rendered!);
		});
		this.#state = {
			doc,
			entries,
			labels,
			inputs,
			set: withChildLookup(createDecorationSet(doc, decorations)),
		};
		return this.#state;
	}

	/**
	 * The pass of `previous` with text typed, deleted or pasted inside one paragraph whose display
	 * does not read its content: no paragraph's display changes, so the set is only mapped.
	 */
	typed(previous: ProseMirrorNode, edit: TextblockEdit, doc: ProseMirrorNode) {
		if (
			this.#state?.doc !== previous ||
			edit.before.type.name !== 'paragraph' ||
			this.contentSensitive.has(edit.before)
		)
			return undefined;
		const { entries, inputs } = this.#state;
		const index = firstFrom(entries, edit.pos);
		const entry = entries[index];
		if (entry?.pos !== edit.pos || entry.node !== edit.before) return undefined;
		// Text of another size, or a drawing, moves the lines of multiple spacing.
		if (this.#lift(edit.after, entry.effective, inputs) !== entry.lift) return undefined;
		entry.node = edit.after;
		const delta = edit.after.nodeSize - edit.before.nodeSize;
		for (let next = index + 1; next < entries.length; next++) entries[next]!.pos += delta;
		const set = withChildLookup(this.#state.set.map(edit.map, doc));
		this.#state = { ...this.#state, doc, set };
		return this.#state;
	}

	/**
	 * The pass of `previous` after an edit that replaced a few top-level blocks, or `undefined`
	 * when the edit reached too much of the document for that to be quicker than a full pass.
	 */
	update(previous: ProseMirrorNode, doc: ProseMirrorNode, inputs: PassInputs) {
		const state = this.#state;
		if (state?.doc !== previous) return undefined;
		const range = blockRangeEdit(state.doc, doc, incrementalBlockLimit(doc));
		if (!range) return undefined;
		const { entries } = state;
		const low = firstFrom(entries, range.from);
		const high = firstFrom(entries, range.toBefore);
		const fresh = this.#entries(doc, inputs, range.fromIndex, range.toIndexAfter);
		const removed = entries.splice(low, high - low, ...fresh);
		const delta = range.toAfter - range.toBefore;
		const freshEnd = low + fresh.length;
		for (let index = freshEnd; index < entries.length; index++) entries[index]!.pos += delta;
		const oldPos = (index: number) => entries[index]!.pos - (index >= freshEnd ? delta : 0);

		// Only a numbered paragraph or a section break moves a list counter: other edits keep
		// every label.
		let { labels } = state;
		const dirty: number[] = [];
		const counts = (entry: Entry) =>
			movesListCounter(entry.node, this.project(entry.node, inputs.mode).value, labels, inputs);
		if (removed.some(counts) || fresh.some(counts)) {
			labels = this.#labels(doc, inputs);
			entries.forEach((entry, index) => {
				const label = labels.get(idOf(entry.node));
				if ((index < low || index >= freshEnd) && !sameLabel(label, entry.label)) dirty.push(index);
				entry.label = label;
			});
		} else for (const entry of fresh) entry.label = labels.get(idOf(entry.node));

		// The entries to redraw: the new ones, those whose label changed, and their neighbours.
		const spans: [number, number][] = [];
		const reach = (from: number, to: number) => {
			const start = Math.max(0, from - REACH_BEFORE);
			const end = Math.min(entries.length, to + REACH_AFTER);
			const last = spans.at(-1);
			if (last && start <= last[1]) last[1] = Math.max(last[1], end);
			else spans.push([start, end]);
		};
		for (const index of dirty.filter((index) => index < low)) reach(index, index + 1);
		reach(low, freshEnd);
		for (const index of dirty.filter((index) => index >= freshEnd)) reach(index, index + 1);
		const count = spans.reduce((sum, [from, to]) => sum + to - from, 0);
		if (count > Math.max(64, entries.length / 3)) return undefined;

		const stale = state.set
			.find(range.from, range.toBefore)
			.filter((decoration) => decoration.from >= range.from && decoration.to <= range.toBefore);
		const added: Decoration[] = [];
		for (const [from, to] of spans) {
			const rendered = this.#render(entries, from, to, inputs);
			rendered.forEach((attrs, offset) => {
				const index = from + offset;
				const entry = entries[index]!;
				const isFresh = index >= low && index < freshEnd;
				if (!isFresh && attrs === entry.rendered) return;
				if (!isFresh) {
					const start = oldPos(index);
					const end = start + entry.node.nodeSize;
					stale.push(
						...state.set
							.find(start, end)
							.filter((decoration) => decoration.from === start && decoration.to === end),
					);
				}
				entry.rendered = attrs;
				added.push(Decoration.node(entry.pos, entry.pos + entry.node.nodeSize, attrs));
			});
		}
		const set = withChildLookup(
			removeDecorations(state.set, stale).map(range.map, doc).add(doc, added),
		);
		this.#state = { doc, entries, labels, inputs, set };
		return this.#state;
	}
}
