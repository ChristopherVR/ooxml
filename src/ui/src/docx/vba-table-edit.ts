import { closeRect } from 'ooxml-core/docx/ui';
import { VbaHostError, type wordVbaHost } from 'ooxml-core/vba/run';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import { paragraphIdFactory } from './table-commands';
import { dispatchTableEdit } from './table-edit-transaction';
import { cellEditTransaction, restructureContext } from './table-restructure-commands';
import { bodyStory } from './vba-story';

type Edit = Parameters<NonNullable<Parameters<typeof wordVbaHost>[0]['editTable']>>[0];
function unsupported(): never {
	throw new VbaHostError(4605, 'The table cannot be restructured without losing document content.');
}

function plainTable(core: EditorCore, table: ProseMirrorNode) {
	const source = core.model.blocks.find(
		(block) => block.type === 'table' && block.id === table.attrs.id,
	);
	if (source?.type === 'table') {
		if (source.contentControl || source.outerContentControls?.length) unsupported();
		// A continuation has no visible node. Reject hidden data rather than discarding it.
		for (const row of source.rows)
			for (const cell of row) {
				if (cell.cellRevision || cell.contentControl) unsupported();
				if (
					cell.verticalMerge === 'continue' &&
					(cell.sourceBlocks?.length ||
						cell.nestedTables?.length ||
						cell.paragraphs.length !== 1 ||
						cell.paragraphs[0]!.runs.some((run) => run.text !== ''))
				)
					unsupported();
			}
	}
	if (table.attrs.contentControl || table.attrs.propertyRevision) unsupported();
	const paragraphs = new Set<ProseMirrorNode>();
	table.descendants((node) => {
		const a = node.attrs;
		if (
			a.contentControl ||
			a.outerContentControls?.length ||
			a.cellRevision ||
			a.propertyRevision ||
			a.properties?.revision ||
			a.properties?.contentControl ||
			a.permissions ||
			a.bookmarks?.length ||
			a.bookmarkAnchors ||
			a.markRevision ||
			a.markInsertion ||
			a.numberingRevision ||
			a.formatRevision
		)
			unsupported();
		if (node.type.name === 'paragraph' && node.childCount) paragraphs.add(node);
		if (
			node.isInline &&
			(!node.isText ||
				node.marks.some((mark) =>
					[
						'field',
						'insertion',
						'deletion',
						'comment',
						'inlineCommentAnchors',
						'contentControl',
					].includes(mark.type.name),
				))
		)
			unsupported();
	});
	return paragraphs;
}

/** Reuse the editor's merge/split transactions without first dispatching a selection.
 * All validation, including the complete resulting grid, precedes the single undo step. */
export function editDocumentTable(
	core: EditorCore,
	view: EditorView,
	story: ReturnType<typeof bodyStory>,
	edit: Edit,
) {
	if (core.targetView() !== view) throw new VbaHostError(4605);
	const { doc, selection } = view.state;
	const destination = edit.kind === 'merge' ? edit.destination : edit.source;
	const { from, to } = story.positions(
		Math.min(edit.source, destination),
		Math.max(edit.source, destination),
	);
	const ctx = restructureContext(view, true, TextSelection.create(doc, from, to));
	if (!ctx || ctx.nested) unsupported();
	const { table, tablePos } = ctx;
	const width = ctx.skeleton.grid?.length;
	if (!width) unsupported();
	const split = edit.kind === 'split' ? edit : undefined;
	const height = table.childCount + (split?.rows ?? 1) - 1;
	if (height * (width + (split?.columns ?? 1) - 1) > 4096) throw new VbaHostError(7);
	if (edit.kind === 'merge') {
		// Refuse a rectangle that would expand to consume an adjoining merge
		// or leave the first supplied cell at a different physical address.
		const rect = closeRect(ctx.skeleton, ctx.mergeRect);
		const first = ctx.selected[0]!.slot;
		const last = ctx.selected.at(-1)!.slot;
		if (
			!rect ||
			rect.firstCol !== first.col ||
			rect.firstRow !== first.row ||
			rect.lastCol !== last.col + last.span - 1 ||
			rect.lastRow !== last.row + Number(last.cell.attrs.rowspan) - 1
		)
			unsupported();
	}
	const paragraphs = plainTable(core, table);
	const tr = cellEditTransaction(view, ctx, paragraphIdFactory(view), split);
	if (!tr) unsupported();
	const result = tr.doc.nodeAt(tablePos);
	if (!result || result.type.name !== 'table') unsupported();
	result.descendants((node) => {
		if (node.type.name === 'paragraph' && node.childCount && !paragraphs.delete(node))
			unsupported();
	});
	if (paragraphs.size) unsupported();
	const current = story.tables().findIndex((t) => t.start <= edit.source && t.end > edit.source);
	if (!bodyStory(tr.doc).tables()[current]?.rows) unsupported();
	if (selection.to <= tablePos || selection.from >= tablePos + table.nodeSize)
		tr.setSelection(selection.map(tr.doc, tr.mapping));
	dispatchTableEdit(view, tr);
	if (view.state.doc === doc) throw new VbaHostError(4605);
}
