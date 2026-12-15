import { closeHistory } from 'prosemirror-history';
import type { Mark, Node as ProseMirrorNode } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { applyRunFormattingPatch, type RunFormattingPatch } from 'ooxml-core/docx/ui';
import { VbaHostError, type wordVbaHost } from 'ooxml-core/vba/run';
import { readFontFormat } from './font-format';
import { runOf } from './run-styles';
import type { bodyStory } from './vba-story';

type Port = Required<
	Pick<Parameters<typeof wordVbaHost>[0], 'font' | 'formatFont' | 'writerCaret'>
> & {
	insertionMarks: (doc: ProseMirrorNode, pos: number) => readonly Mark[];
};
type Span = Parameters<Port['font']>[0];
type Patch = Parameters<Port['formatFont']>[1];
type Body = ReturnType<typeof bodyStory>;

function target(
	state: EditorState,
	body: Body,
	{ start, end }: Span,
	active: boolean,
	writing: boolean,
) {
	const { doc, selection } = state;
	const text = body.text;
	// Formatting excludes the end-of-cell and paragraph markers. A marker
	// alone is not an insertion point and cannot receive direct run properties.
	let stop = end;
	if (end > start && text[end - 1] === '\r') stop--;
	else if (end - start >= 2 && text.endsWith('\r\u0007', end)) stop -= 2;
	if (
		/[\u0007\ufffc\p{Cs}]/u.test(text.slice(start, stop)) ||
		/[\uDC00-\uDFFF]/u.test(text.charAt(start))
	)
		throw new VbaHostError(4605);
	const { from, to } = body.positions(start, stop);
	if (from === to) {
		const point = doc.resolve(from);
		const { attrs } = point.parent;
		if (
			writing &&
			(attrs.contentControl ||
				attrs.outerContentControls ||
				attrs.permissions ||
				attrs.formatRevision)
		)
			throw new VbaHostError(4605);
		if (
			active &&
			start === end &&
			selection instanceof TextSelection &&
			selection.empty &&
			selection.from === from
		)
			return selection;
		if (writing && start === end && !active) return TextSelection.create(doc, from);
		if (writing)
			throw new VbaHostError(4605, 'Only a visible insertion point can set typing properties.');
		// Word reports the next character at a range boundary. The final
		// paragraph mark has no following character, so use the caret there.
		const after = point.nodeAfter;
		if (after?.isText) return TextSelection.create(doc, from, from + after.nodeSize);
	}
	let pieces = 0;
	doc.nodesBetween(from, to, (node) => {
		if (++pieces > 4096) throw new VbaHostError(7);
		if (!writing) return;
		if (
			node.type.name === 'paragraph' &&
			(node.attrs.contentControl ||
				node.attrs.outerContentControls ||
				node.attrs.permissions ||
				node.attrs.formatRevision)
		)
			throw new VbaHostError(4605);
		if (
			node.isInline &&
			((!node.isText && node.type.name !== 'hardBreak') ||
				node.marks.some((mark) => mark.attrs.props?.formatRevision))
		)
			throw new VbaHostError(4605);
	});
	return TextSelection.create(doc, from, to);
}

function properties(patch: Patch, node: ProseMirrorNode): RunFormattingPatch {
	if (patch.family !== undefined) {
		// An explicit Latin family supersedes a theme reference, while
		// separately specified East Asian and complex script faces survive.
		const { ascii: _ascii, hAnsi: _hAnsi, ...scripts } = runOf(node)?.fontTheme ?? {};
		return {
			fontFamily: patch.family,
			fontFamilyHAnsi: undefined,
			fontTheme: Object.keys(scripts).length ? scripts : undefined,
		};
	}
	if (patch.size !== undefined) return { fontSize: patch.size };
	return patch.bold !== undefined ? { bold: patch.bold } : { italic: patch.italic };
}

export function documentFont(
	live: () => EditorView,
	writable: () => EditorView,
	story: (doc: ProseMirrorNode) => Body,
	guard: (doc: ProseMirrorNode, from: number, to: number) => void,
): Port {
	// Writer's insertion properties belong to this document position and
	// never replace the live editor's selection or stored typing marks.
	let revision: ProseMirrorNode | undefined;
	const pending = new Map<number, { marks: readonly Mark[]; patch: Patch }>();
	const at = (doc: ProseMirrorNode, pos: number) => {
		if (revision !== doc) {
			revision = doc;
			pending.clear();
		}
		return pending.get(pos);
	};
	return {
		insertionMarks(doc, pos) {
			return at(doc, pos)?.marks ?? doc.resolve(pos).marks();
		},
		writerCaret: {
			font(point) {
				const { state } = live();
				const { from } = story(state.doc).positions(point, point);
				const selection = TextSelection.create(state.doc, from);
				return { ...readFontFormat(state, selection), ...at(state.doc, from)?.patch };
			},
			formatFont(point, patch) {
				const view = writable();
				const { state } = view;
				const selection = target(
					state,
					story(state.doc),
					{ start: point, end: point },
					false,
					true,
				);
				const pos = selection.from;
				guard(state.doc, pos, pos);
				const prior = at(state.doc, pos);
				if (!prior && pending.size >= 256) throw new VbaHostError(7);
				const draft = EditorState.create({
					doc: state.doc,
					selection,
					storedMarks: prior?.marks ?? selection.$from.marks(),
				});
				applyRunFormattingPatch((_state, node) => properties(patch, node))(
					draft,
					(tr) => {
						if (!tr.storedMarks) throw new VbaHostError(4605);
						pending.set(pos, { marks: tr.storedMarks, patch: { ...prior?.patch, ...patch } });
					},
					view,
				);
			},
		},
		font(span, active) {
			const { state } = live();
			return readFontFormat(state, target(state, story(state.doc), span, active, false));
		},
		formatFont(span, patch, active) {
			const view = writable();
			const { state } = view;
			const selection = target(state, story(state.doc), span, active, true);
			guard(state.doc, selection.from, selection.to);
			// A detached collapsed Word Range accepts Font assignments but
			// never changes the following character or a subsequent insertion.
			if (selection.empty && !active) return;
			// Use the editor's run command with an isolated range. Restore the live
			// selection on the same transaction, without dispatching a temporary selection.
			const draft = selection.empty ? state : EditorState.create({ doc: state.doc, selection });
			applyRunFormattingPatch((_state, node) => properties(patch, node))(
				draft,
				(tr) => {
					if (selection.empty) {
						view.dispatch(tr);
						return;
					}
					if (tr.doc.eq(state.doc)) return;
					tr.setSelection(state.selection.map(tr.doc, tr.mapping)).setStoredMarks(
						state.storedMarks,
					);
					view.dispatch(closeHistory(tr));
					if (view.state.doc === state.doc) throw new VbaHostError(4605);
				},
				view,
			);
		},
	};
}
