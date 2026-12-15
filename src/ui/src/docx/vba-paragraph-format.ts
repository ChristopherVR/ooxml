import { closeHistory } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { alignFromJustification, type DocumentModel } from 'ooxml-core/docx';
import { VbaHostError, type wordVbaHost } from 'ooxml-core/vba/run';
import { paragraphAttrChanges, paragraphFormatOf, resolvedAttrs } from './paragraph-format';
import { tableStyleAt } from './styled-paragraphs';
import type { bodyStory } from './vba-story';

type Port = Required<
	Pick<Parameters<typeof wordVbaHost>[0], 'paragraphFormat' | 'formatParagraph'>
>;
type Span = Parameters<Port['paragraphFormat']>[0];
type Patch = Parameters<Port['formatParagraph']>[1];
type Body = ReturnType<typeof bodyStory>;

function targets(doc: ProseMirrorNode, body: Body, { start, end }: Span, model: DocumentModel) {
	const { from, to } = body.positions(start, end);
	const a = doc.resolve(from),
		b = doc.resolve(to);
	// Formatting applies to entire paragraphs, even for a collapsed cursor.
	// Stay in one story, or within one ordinary cell of a rectangular table.
	if (a.depth !== 1 || b.depth !== 1) {
		const table = body.tables().find((t) => t.start <= start && t.end > end);
		if (a.depth !== 4 || b.depth !== 4 || !table?.rows || a.before(-1) !== b.before(-1))
			throw new VbaHostError(4605);
	}
	const first = a.start(),
		last = b.end();
	if (last - first > 1_000_000) throw new VbaHostError(7);
	const entries: { node: ProseMirrorNode; pos: number; attrs: Record<string, unknown> }[] = [];
	let nodes = 0;
	doc.nodesBetween(first, last, (node, pos) => {
		if (++nodes > 4096) throw new VbaHostError(7);
		// A range with both endpoints in the body can still enclose a whole table.
		if (a.depth === 1 && node.type.name === 'table') throw new VbaHostError(4605);
		if (node.type.name !== 'paragraph') return;
		const attrs = resolvedAttrs(node.attrs, model, tableStyleAt(doc, pos, model)?.paragraph);
		// The paragraph dialog only edits ordinary point spacing and four
		// physical alignments. Do not misreport or replace richer properties.
		if (
			attrs.spacingBeforeAuto ||
			attrs.spacingAfterAuto ||
			/\b(?:beforeLines|afterLines|beforeAutospacing|afterAutospacing)\s*=/u.test(
				String(attrs.sourceParagraphPropertiesXml ?? ''),
			) ||
			(attrs.justification &&
				!['both', 'left', 'right', 'start', 'end', 'justify', 'center'].includes(
					String(attrs.justification),
				))
		)
			throw new VbaHostError(4605);
		entries.push({ node, pos, attrs });
	});
	if (!entries.length) throw new VbaHostError(4605);
	return { entries, first, last };
}

type Entry = ReturnType<typeof targets>['entries'][number];

function changes({ node, attrs }: Entry, patch: Patch) {
	const { align, ...spacing } = patch;
	if (align === 'start' || align === 'end')
		return {
			align: alignFromJustification(align, attrs.direction === 'rtl'),
			justification: align,
		};
	const out = paragraphAttrChanges(node, align ? { align } : spacing);
	if (align === 'justify') out.justification = 'both';
	return out;
}

export function documentParagraphFormat(
	live: () => EditorView,
	writable: () => EditorView,
	story: (doc: ProseMirrorNode) => Body,
	model: () => DocumentModel,
	guard: (doc: ProseMirrorNode, from: number, to: number) => void,
): Port {
	return {
		paragraphFormat(span, logical) {
			const { doc } = live().state;
			const { entries } = targets(doc, story(doc), span, model());
			const values = entries.map(({ attrs }) => {
				const { align, beforePt, afterPt } = paragraphFormatOf(attrs);
				const jc = attrs.justification;
				const relative = jc === 'start' || jc === 'end' ? jc : !attrs.align ? 'start' : undefined;
				return { align: logical && relative ? relative : align, beforePt, afterPt } as const;
			});
			const first = values[0]!;
			const common = <K extends keyof typeof first>(field: K) =>
				values.every((v) => v[field] === first[field]) ? first[field] : null;
			return { align: common('align'), beforePt: common('beforePt'), afterPt: common('afterPt') };
		},
		formatParagraph(span, patch) {
			const view = writable();
			const { state } = view;
			const { doc } = state;
			const { entries, first, last } = targets(doc, story(doc), span, model());
			guard(doc, first, last);
			const tr = state.tr;
			for (const entry of entries) {
				const { attrs } = entry.node;
				if (
					attrs.contentControl ||
					attrs.outerContentControls ||
					attrs.permissions ||
					attrs.markRevision ||
					attrs.markInsertion ||
					attrs.formatRevision ||
					attrs.numberingRevision
				)
					throw new VbaHostError(4605);
				for (const [key, value] of Object.entries(changes(entry, patch)))
					if (attrs[key] !== value) tr.setNodeAttribute(entry.pos, key, value);
			}
			if (!tr.docChanged) return;
			// Attribute steps leave all positions unchanged. Keep the real selection
			// and its typing marks instead of selecting the macro's target range.
			view.dispatch(closeHistory(tr.setStoredMarks(state.storedMarks)));
			if (view.state.doc === doc) throw new VbaHostError(4605);
		},
	};
}
