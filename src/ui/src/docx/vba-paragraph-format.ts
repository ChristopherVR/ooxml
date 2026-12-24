import { closeHistory } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { alignFromJustification, resolveStyleNumbering, type DocumentModel } from 'ooxml-core/docx';
import { VbaHostError, type wordVbaHost } from 'ooxml-core/vba/run';
import { paragraphAttrChanges, paragraphFormatOf, resolvedAttrs } from './paragraph-format';
import { tableStyleAt } from './styled-paragraphs';
import type { bodyStory } from './vba-story';

type Port = Required<
	Pick<Parameters<typeof wordVbaHost>[0], 'paragraphFormat' | 'formatParagraph'>
>;
type Span = Parameters<Port['paragraphFormat']>[0];
type Patch = Parameters<Port['formatParagraph']>[1];
type State = ReturnType<Port['paragraphFormat']>;
type Body = ReturnType<typeof bodyStory>;

function targets(doc: ProseMirrorNode, body: Body, { start, end }: Span, model: DocumentModel) {
	const { from, to } = body.formatPositions(start, end);
	const a = doc.resolve(from),
		b = doc.resolve(to);
	// Formatting applies to entire paragraphs, even for a collapsed cursor.
	// Only body paragraphs and visible cells of validated top-level tables.
	if (![1, 4].includes(a.depth) || ![1, 4].includes(b.depth)) throw new VbaHostError(4605);
	const first = a.start(),
		last = b.end();
	if (last - first > 1_000_000) throw new VbaHostError(7);
	const entries: { node: ProseMirrorNode; pos: number; attrs: Record<string, unknown> }[] = [];
	let nodes = 0;
	doc.nodesBetween(first, last, (node, pos) => {
		if (++nodes > 4096) throw new VbaHostError(7);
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

const twips = (points: number) => Math.round(points * 20);

/** The indents in points. One that a list, `w:leftChars` or a right-to-left paragraph decides is
 * left out, so that a macro meets an error and not a wrong number. */
function indents({ node, attrs }: Entry, model: DocumentModel) {
	if (attrs.direction === 'rtl' || byCharacters(node)) return {};
	const own = node.attrs;
	const numId =
		own.numId ??
		(model.paragraphStyles &&
			resolveStyleNumbering(own.style ?? undefined, model.paragraphStyles)?.numId);
	const { leftInches, rightInches, special, specialInches } = paragraphFormatOf(attrs);
	const points = (inches: number) => Math.round(inches * 1440) / 20;
	return {
		rightPt: points(rightInches),
		...((!numId || (own.indentStartTwips ?? own.indentLeftTwips) != null) && {
			leftPt: points(leftInches),
		}),
		...((!numId || (own.firstLineTwips ?? own.hangingTwips) != null) && {
			firstLinePt: points(special === 'hanging' ? -specialInches : specialInches),
		}),
	};
}

/** Indents counted in characters win over the ones in points. */
function byCharacters(node: ProseMirrorNode) {
	return /\b(?:left|right|start|end|firstLine|hanging)Chars\s*=/u.test(
		String(node.attrs.sourceParagraphPropertiesXml ?? ''),
	);
}

/** The attributes the Paragraph dialog cannot set: negative indents and a line rule alone. */
function lineAndIndents({ node, attrs }: Entry, patch: Patch) {
	const { lineRule, linePt, leftPt, rightPt, firstLinePt } = patch;
	const out: Record<string, unknown> = {};
	if (lineRule !== undefined || linePt !== undefined) {
		// A distance and its rule are one setting: write the inherited half too.
		out.lineSpacingRule =
			lineRule === undefined
				? (attrs.lineSpacingRule ?? 'auto')
				: lineRule === 'exactly'
					? 'exact'
					: lineRule === 'atLeast'
						? 'atLeast'
						: 'auto';
		out.lineSpacingTwips = linePt === undefined ? attrs.lineSpacingTwips || 240 : twips(linePt);
	}
	if (leftPt === undefined && rightPt === undefined && firstLinePt === undefined) return out;
	if (attrs.direction === 'rtl' || byCharacters(node)) throw new VbaHostError(4605);
	// An inherited logical indent would win over a physical one.
	if (leftPt !== undefined)
		out[attrs.indentStartTwips != null ? 'indentStartTwips' : 'indentLeftTwips'] = twips(leftPt);
	if (rightPt !== undefined)
		out[attrs.indentEndTwips != null ? 'indentEndTwips' : 'indentRightTwips'] = twips(rightPt);
	if (firstLinePt !== undefined) {
		// 0 is written, because it also ends the indent of a style or list.
		out.firstLineTwips = firstLinePt < 0 ? null : twips(firstLinePt);
		out.hangingTwips = firstLinePt < 0 ? twips(-firstLinePt) : null;
	}
	return out;
}

function changes(entry: Entry, patch: Patch) {
	const { node, attrs } = entry;
	const { align, beforePt, afterPt, keepNext, keepLines, pageBreakBefore, widowControl } = patch;
	if (align === 'start' || align === 'end')
		return {
			align: alignFromJustification(align, attrs.direction === 'rtl'),
			justification: align,
		};
	const out = {
		...paragraphAttrChanges(node, {
			...(align && { align }),
			...(beforePt !== undefined && { beforePt }),
			...(afterPt !== undefined && { afterPt }),
			...(keepNext !== undefined && { keepNext }),
			...(keepLines !== undefined && { keepLines }),
			...(pageBreakBefore !== undefined && { pageBreakBefore }),
			...(widowControl !== undefined && { widowControl }),
		}),
		...lineAndIndents(entry, patch),
	};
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
			const values = entries.map((entry): State => {
				const { attrs } = entry;
				const format = paragraphFormatOf(attrs);
				const { align, beforePt, afterPt, keepNext, keepLines, pageBreakBefore, widowControl } =
					format;
				const jc = attrs.justification;
				const relative = jc === 'start' || jc === 'end' ? jc : !attrs.align ? 'start' : undefined;
				return {
					align: logical && relative ? relative : align,
					...{ beforePt, afterPt, keepNext, keepLines, pageBreakBefore, widowControl },
					lineRule: format.lineRule,
					linePt: (Number(attrs.lineSpacingTwips) || 240) / 20,
					...indents(entry, model()),
				};
			});
			// Null where the paragraphs differ, and nothing where one of them cannot tell.
			const common: Partial<Record<keyof State, unknown>> = {};
			for (const key of Object.keys(values[0]!) as (keyof State)[])
				if (values.every((v) => key in v))
					common[key] = values.every((v) => v[key] === values[0]![key]) ? values[0]![key] : null;
			return common as State;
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
