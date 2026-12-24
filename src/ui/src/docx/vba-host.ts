import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { closeHistory } from 'prosemirror-history';
import { isFormsProtected } from 'ooxml-core/docx/ui';
import { VbaHostError, wordVbaHost, writerVbaHost } from 'ooxml-core/vba/run';
import { DEFAULT_FILE_NAME } from './editor-attributes';
import type { EditorCore } from './editor-core';
import { bodyStory } from './vba-story';
import { editDocumentTable } from './vba-table-edit';
import { documentParagraphFormat } from './vba-paragraph-format';
import { documentFont } from './vba-font';
import { MACRO_EDIT_META } from './form-field-macros';
import { documentFormFields } from './vba-form-fields';
import { replaceTargets } from './search-document';
import {
	bookmarkNameProblem,
	bookmarkRanges,
	deleteBookmark,
	setBookmark,
} from './bookmark-commands';

/** A macro must never turn the visible result of a field or a tracked change into ordinary
 * text, or merge across a table cell, section, bookmark or permission boundary. */
function requirePlainRange(
	core: EditorCore,
	doc: ProseMirrorNode,
	from: number,
	to: number,
	operation: 'format' | 'replace' | 'split',
): void {
	const a = doc.resolve(from);
	const b = doc.resolve(to);
	const joins = !a.sameParent(b);
	const refuse = (): never => {
		throw new VbaHostError(4605, 'This range contains document structure that must be preserved.');
	};
	const sameCell =
		a.depth === 4 &&
		b.depth === 4 &&
		a.node(-1).type.name === 'tableCell' &&
		a.before(-1) === b.before(-1);
	// Formatting can span cells. Plain text replacements still cannot
	// join distinct cells or move paragraphs through table boundaries.
	if (operation !== 'format' && joins && !sameCell && (a.depth !== 1 || b.depth !== 1)) refuse();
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
		if (
			node.type.name === 'table' ||
			node.type.name === 'tableCell' ||
			node.type.name === 'tableRow'
		) {
			if (
				node.attrs.contentControl ||
				node.attrs.cellRevision ||
				node.attrs.propertyRevision ||
				node.attrs.properties?.contentControl ||
				node.attrs.properties?.revision
			)
				refuse();
			return true;
		}
		if (
			node.type.name === 'paragraph' &&
			sameCell &&
			(node.attrs.contentControl || node.attrs.outerContentControls || node.attrs.permissions)
		)
			refuse();
		if (joins && node.type.name !== 'paragraph') refuse();
		if (node.type.name === 'paragraph' && (joins || operation === 'split')) {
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

export function documentVbaHost(
	core: EditorCore,
	signal?: AbortSignal,
	dialect: 'word' | 'writer' = 'word',
) {
	const generation = core.loadGeneration;
	let current: ProseMirrorNode | undefined;
	let snapshot: ReturnType<typeof bodyStory> | undefined;
	const story = (doc: ProseMirrorNode) => {
		if (!snapshot || current !== doc) {
			current = doc;
			snapshot = bodyStory(doc, dialect === 'word');
		}
		return snapshot;
	};
	const live = () => {
		const view = core.view;
		if (signal?.aborted || generation !== core.loadGeneration || !view || view.isDestroyed)
			throw new VbaHostError(424);
		return view;
	};
	const writable = (allowed: boolean) => {
		const view = live();
		if (
			!allowed ||
			!view.editable ||
			core.readOnly ||
			!core.canEditBody() ||
			core.collab.active ||
			core.recordsChanges()
		)
			throw new VbaHostError(70);
		return view;
	};
	const writableMetadata = () => writable(!core.model.protection?.enforced);
	let selected:
		| { selection: TextSelection; doc: ProseMirrorNode; start: number; end: number }
		| undefined;
	const host = dialect === 'writer' ? writerVbaHost : wordVbaHost;
	const guard = (doc: ProseMirrorNode, from: number, to: number) =>
		requirePlainRange(core, doc, from, to, 'format');
	const font = documentFont(live, writableMetadata, story, guard);
	const paragraph = documentParagraphFormat(live, writableMetadata, story, () => core.model, guard);
	const preserveSelection = (apply: () => void) => {
		const view = live();
		const before = view.state;
		apply();
		// The visible selection never includes an end-of-cell marker. Keep
		// its logical bounds when a formatting transaction maps that selection.
		const { selection, doc } = view.state;
		if (
			selected?.selection === before.selection &&
			selected.doc === before.doc &&
			selection instanceof TextSelection &&
			selection.eq(before.selection)
		)
			selected = { ...selected, selection, doc };
	};
	return host({
		font: font.font,
		writerCaret: font.writerCaret,
		formatFont: (...args) => preserveSelection(() => font.formatFont(...args)),
		paragraphFormat: paragraph.paragraphFormat,
		formatParagraph: (...args) => preserveSelection(() => paragraph.formatParagraph(...args)),
		tables: () => story(live().state.doc).tables(),
		editTable: (edit) => {
			const view = writableMetadata();
			editDocumentTable(core, view, story(view.state.doc), edit);
		},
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
			// The logical selection can include an end-of-cell marker.
			// Its visible endpoint is inside the cell, before that marker.
			const visibleEnd =
				end - start >= 2 && body.text.endsWith('\r\u0007', end) ? body.visibleEnd(end) : end;
			const { from, to } = body.positions(Math.min(start, tail), Math.min(visibleEnd, tail));
			const selection = TextSelection.create(doc, from, to);
			view.dispatch(
				view.state.tr.setSelection(selection).setMeta(MACRO_EDIT_META, true).scrollIntoView(),
			);
			selected = { selection, doc, start, end };
		},
		...documentFormFields(live, story, () => {
			const { protection } = core.model;
			// A form protected for filling in still takes the values of its fields.
			return writable(!protection?.enforced || isFormsProtected(protection));
		}),
		bookmarks: () => story(live().state.doc).bookmarks(),
		setBookmark: (name, { start, end }) => {
			const view = writableMetadata();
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
			const view = writableMetadata();
			const { doc } = view.state;
			if (!deleteBookmark(view, name) || doc === view.state.doc) throw new VbaHostError(4605);
		},
		text: () => {
			if (signal?.aborted || generation !== core.loadGeneration) throw new VbaHostError(424);
			const view = core.view;
			return view && !view.isDestroyed ? story(view.state.doc).text : '\r';
		},
		replaceText: ({ start, end }, value, typing) => {
			const view = core.view;
			if (
				signal?.aborted ||
				generation !== core.loadGeneration ||
				!view ||
				view.isDestroyed ||
				!view.editable ||
				core.readOnly ||
				!core.canEditBody() ||
				core.model.protection?.enforced ||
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
				requirePlainRange(
					core,
					doc,
					fromPos,
					toPos,
					replacement.includes('\r') ? 'split' : 'replace',
				);
				if ((replacement.match(/[\r\v]/g)?.length ?? 0) > 4096) throw new VbaHostError(7);
				const { selection, storedMarks } = view.state;
				const useMarks =
					typing &&
					storedMarks &&
					selection.empty &&
					selection.from === fromPos &&
					fromPos === toPos;
				const tr = replaceTargets(view.state, [
					{
						from: fromPos,
						to: toPos,
						...(fromPos === toPos && {
							insertionMarks: useMarks ? storedMarks : font.insertionMarks(doc, fromPos),
						}),
						parts: [{ kind: 'text', text: replacement }],
					},
				]);
				const expected = text.slice(0, start) + replacement + text.slice(to);
				if (bodyStory(tr.doc).text !== expected)
					throw new VbaHostError(4605, 'The replacement would change surrounding text.');
				view.dispatch(tr.setMeta(MACRO_EDIT_META, true));
				if (view.state.doc === doc) throw new VbaHostError(4605, 'The selected text is protected.');
			}
			return start + replacement.length + (keepsMark ? 1 : 0);
		},
	});
}
