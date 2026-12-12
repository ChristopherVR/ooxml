import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { closeHistory } from 'prosemirror-history';
import { VbaHostError, wordVbaHost } from 'ooxml-core/vba/run';
import { DEFAULT_FILE_NAME } from './editor-attributes';
import type { EditorCore } from './editor-core';
import { replaceTargets } from './search-document';
import {
	bookmarkNameProblem,
	bookmarkRanges,
	deleteBookmark,
	setBookmark,
} from './bookmark-commands';

function bodyStory(doc: ProseMirrorNode) {
	const paragraphs: {
		start: number;
		end: number;
		pos: number;
		editableOffsets: boolean;
		cellEnd: boolean;
	}[] = [];
	const chunks: string[] = [];
	let start = 0;
	doc.descendants((node, pos, parent, index) => {
		if (node.type.name !== 'paragraph') return true;
		const text = node.textBetween(0, node.content.size, '', (leaf) =>
			leaf.type.name === 'hardBreak' ? '\v' : '\uFFFC',
		);
		const end = start + text.length;
		const cellEnd = parent?.type.name === 'tableCell' && index === parent.childCount - 1;
		paragraphs.push({
			start,
			end,
			pos: pos + 1,
			editableOffsets: text.length === node.content.size,
			cellEnd,
		});
		const mark = cellEnd ? '\r\u0007' : '\r';
		chunks.push(text, mark);
		start = end + mark.length;
		return false;
	});
	const text = chunks.join('') || '\r';
	// Editor positions include structural nodes. Word positions count story
	// characters, including the paragraph and end-of-cell markers.
	const convert = (offset: number, from: 'pos' | 'start') => {
		let lo = 0,
			hi = paragraphs.length;
		while (lo < hi) {
			const mid = (lo + hi) >>> 1;
			if (paragraphs[mid]![from] <= offset) lo = mid + 1;
			else hi = mid;
		}
		const paragraph = paragraphs[lo - 1];
		if (!paragraph?.editableOffsets) return;
		const delta = offset - paragraph[from];
		if (delta < 0 || delta > paragraph.end - paragraph.start) return;
		return (from === 'pos' ? paragraph.start : paragraph.pos) + delta;
	};
	const span = (from: number, to: number) => {
		const start = convert(from, 'pos');
		const end = convert(to, 'pos');
		return start === undefined || end === undefined ? undefined : { start, end };
	};
	const positions = (start: number, end: number) => {
		const from = convert(start, 'start');
		const to = convert(end, 'start');
		if (from === undefined || to === undefined) throw new VbaHostError(4605);
		return { from, to };
	};
	let ranges: { name: string; start: number; end: number }[] | undefined;
	const bookmarks = () =>
		(ranges ??= bookmarkRanges(doc).flatMap(({ name, from, to }) => {
			const bounds = span(from, to);
			return bounds ? [{ name, ...bounds }] : [];
		}));
	return { text, paragraphs, positions, span, bookmarks };
}

/** A macro must never turn the visible result of a field or a tracked change into ordinary
 * text, or merge across a table cell, section, bookmark or permission boundary. */
function requirePlainRange(
	core: EditorCore,
	doc: ProseMirrorNode,
	from: number,
	to: number,
	split: boolean,
): void {
	const a = doc.resolve(from);
	const b = doc.resolve(to);
	const joins = !a.sameParent(b);
	const refuse = (): never => {
		throw new VbaHostError(4605, 'This range contains document structure that must be preserved.');
	};
	if (joins && (a.depth !== 1 || b.depth !== 1)) refuse();
	const sectionEnds = new Set(core.model.sections?.slice(0, -1).map((s) => s.endsAtBlockId));
	const protectedMarks = [
		'field',
		'insertion',
		'deletion',
		'comment',
		'inlineCommentAnchors',
		'contentControl',
	];
	const special = (node: ProseMirrorNode | null) =>
		node?.marks.some((mark) => protectedMarks.includes(mark.type.name)) ||
		(node?.type.name === 'hardBreak' && node.attrs.format);
	if (special(a.nodeAfter) || special(a.nodeBefore)) refuse();
	doc.nodesBetween(from, to, (node) => {
		if (node.isInline) {
			if (special(node) || (!node.isText && node.type.name !== 'hardBreak')) refuse();
			return false;
		}
		if (joins && node.type.name !== 'paragraph') refuse();
		if (node.type.name === 'paragraph' && (joins || split)) {
			const attrs = node.attrs;
			if (
				attrs.contentControl ||
				attrs.outerContentControls ||
				attrs.permissions ||
				attrs.bookmarks?.length ||
				attrs.bookmarkAnchors ||
				attrs.markRevision ||
				attrs.markInsertion ||
				attrs.numberingRevision ||
				attrs.formatRevision ||
				sectionEnds.has(attrs.id)
			)
				refuse();
		}
		return true;
	});
}

export function documentVbaHost(core: EditorCore, signal?: AbortSignal) {
	const generation = core.loadGeneration;
	let current: ProseMirrorNode | undefined;
	let snapshot: ReturnType<typeof bodyStory> | undefined;
	const story = (doc: ProseMirrorNode) => {
		if (!snapshot || current !== doc) {
			current = doc;
			snapshot = bodyStory(doc);
		}
		return snapshot;
	};
	const live = () => {
		const view = core.view;
		if (signal?.aborted || generation !== core.loadGeneration || !view || view.isDestroyed)
			throw new VbaHostError(424);
		return view;
	};
	const writableBookmarks = () => {
		const view = live();
		if (
			!view.editable ||
			!core.canEditBody() ||
			core.collab.active ||
			core.recordsChanges() ||
			core.model.protection?.enforced
		)
			throw new VbaHostError(70);
		return view;
	};
	let selected:
		| { selection: TextSelection; doc: ProseMirrorNode; start: number; end: number }
		| undefined;
	return wordVbaHost({
		name: () => core.shell.chrome?.fileName ?? core.pendingFileName ?? DEFAULT_FILE_NAME,
		revision: () => core.view?.state.doc,
		selection: () => {
			const view = live();
			const { doc, selection } = view.state;
			if (core.targetView() !== view || !(selection instanceof TextSelection)) return;
			if (selected?.selection === selection && selected.doc === doc)
				return { start: selected.start, end: selected.end };
			return story(doc).span(selection.from, selection.to);
		},
		select: ({ start, end }) => {
			const view = live();
			if (core.targetView() !== view) throw new VbaHostError(4605);
			const { doc } = view.state;
			const body = story(doc);
			const tail = body.text.endsWith('\r') ? body.text.length - 1 : body.text.length;
			const { from, to } = body.positions(Math.min(start, tail), Math.min(end, tail));
			const selection = TextSelection.create(doc, from, to);
			view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
			selected = { selection, doc, start, end };
		},
		bookmarks: () => story(live().state.doc).bookmarks(),
		setBookmark: (name, { start, end }) => {
			const view = writableBookmarks();
			if (bookmarkNameProblem(name)) throw new VbaHostError(5828);
			const { doc } = view.state;
			const { from, to } = story(doc).positions(start, end);
			const existing = bookmarkRanges(doc).filter(
				(b) => b.name.toLowerCase() === name.toLowerCase(),
			);
			if (existing.some((b) => !story(doc).span(b.from, b.to))) throw new VbaHostError(4605);
			view.dispatch(closeHistory(setBookmark(view.state.tr, name, from, to)));
			if (doc === view.state.doc) throw new VbaHostError(4605);
		},
		deleteBookmark: (name) => {
			const view = writableBookmarks();
			const { doc } = view.state;
			if (!deleteBookmark(view, name) || doc === view.state.doc) throw new VbaHostError(4605);
		},
		text: () => {
			if (signal?.aborted || generation !== core.loadGeneration) throw new VbaHostError(424);
			const view = core.view;
			return view && !view.isDestroyed ? story(view.state.doc).text : '\r';
		},
		replaceText: ({ start, end }, value) => {
			const view = core.view;
			if (
				signal?.aborted ||
				generation !== core.loadGeneration ||
				!view ||
				view.isDestroyed ||
				!view.editable ||
				core.readOnly ||
				core.collab.active
			)
				throw new VbaHostError(70, 'The document is read-only.');
			if (core.recordsChanges())
				throw new VbaHostError(4605, 'Range.Text editing requires Track Changes to be off.');
			const { doc } = view.state;
			const { paragraphs, text } = story(doc);
			let replacement = value.replace(/\r\n?|\n/g, '\r');
			const keepsMark =
				end > start &&
				text[end - 1] === '\r' &&
				(end === text.length || replacement.endsWith('\r'));
			const to = keepsMark ? end - 1 : end;
			if (keepsMark && replacement.endsWith('\r')) replacement = replacement.slice(0, -1);
			const first = paragraphs.find((item) => item.start <= start && start <= item.end);
			const last = paragraphs.find((item) => item.start <= to && to <= item.end);
			if (
				!first?.editableOffsets ||
				!last?.editableOffsets ||
				/[\p{Cs}\u0000-\u0008\u000c\u000e-\u001f\ufffc\ufffe\uffff]/u.test(replacement)
			)
				throw new VbaHostError(4605, 'This range cannot be replaced with plain text.');
			const fromPos = first.pos + start - first.start;
			const toPos = last.pos + to - last.start;
			const selected = text.slice(start, to);
			if (/[\p{Cs}\uFFFC\u0007]/u.test(selected) || /[\uDC00-\uDFFF]/u.test(text.charAt(start)))
				throw new VbaHostError(
					4605,
					'The range contains part of a character or an embedded object.',
				);
			if (selected !== replacement) {
				requirePlainRange(core, doc, fromPos, toPos, replacement.includes('\r'));
				if ((replacement.match(/[\r\v]/g)?.length ?? 0) > 4096) throw new VbaHostError(7);
				const tr = replaceTargets(view.state, [
					{
						from: fromPos,
						to: toPos,
						parts: [{ kind: 'text', text: replacement }],
					},
				]);
				const expected = text.slice(0, start) + replacement + text.slice(to);
				if (bodyStory(tr.doc).text !== expected)
					throw new VbaHostError(4605, 'The replacement would change surrounding text.');
				view.dispatch(tr);
				if (view.state.doc === doc) throw new VbaHostError(4605, 'The selected text is protected.');
			}
			return start + replacement.length + (keepsMark ? 1 : 0);
		},
	});
}
