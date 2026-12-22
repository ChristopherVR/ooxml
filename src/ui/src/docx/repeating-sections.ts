// Adds and deletes repeating section items, and inserts repeating section and picture content
// controls, in the body, a header or footer, or a note. Loaded on first use. The edit is made on the model
// (`ooxml-core`) and shown as one undoable change of the blocks it touched; one that cannot be
// made, or cannot be saved faithfully, says why instead.
import type { Block, DocumentModel, PendingMediaPart } from 'ooxml-core/docx';
import {
	CONTROL_EDIT_META,
	NEW_CONTROL,
	controlsOf,
	COPIED_COMMENTS_META,
	deletesLocked,
	forcesTrackChanges,
	isSharedDocument,
	loadRepeatingSections,
	placeForControl,
	RESTRUCTURE_TABLE_META,
	sharedNoteId,
	swapInline,
	UNRECORDED_META,
	withControls,
	wordYjsPluginKey,
	type SectionItemEdit,
	type SectionItemRefusal,
} from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { Fragment, type Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, Selection, TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { translate, type EditorLocale, type LocalizationKey } from './localization';
import { showProtectionNotice } from './protection-notice';
import { schema } from './schema';

/**
 * Modules the editor has loaded already, handed over instead of imported: an import here would
 * split each of them into one more file that every suite page lists.
 */
export interface RepeatingSectionTools {
	editTo: typeof import('./apply-model').editTo;
	recordIncomingModel: typeof import('./apply-model').recordIncomingModel;
	docToModel: typeof import('./model-adapter').docToModel;
	modelToDoc: typeof import('./model-adapter').modelToDoc;
	focusView: typeof import('./focus-view').focusView;
	repeatingItemAt: typeof import('./repeating-item-state').repeatingItemAt;
	paragraphIdAt: typeof import('./repeating-item-state').paragraphIdAt;
}

export interface RepeatingSectionsHost {
	model(): DocumentModel;
	/** The model as the file was loaded. */
	loadedModel?(): DocumentModel | undefined;
	/** The body's editor, when the host has one: other views edit a story of their own. */
	bodyView?(): EditorView | undefined;
	/** Whether edits are recorded as tracked changes. */
	recordsChanges?(): boolean;
	/** `customization.forceTrackChanges`: nothing changes without being recorded. */
	forcesTracking?(): boolean;
	newMediaPartName(contentType: string): string;
	stage(partName: string, part: PendingMediaPart): void;
	locale: EditorLocale;
	tools: RepeatingSectionTools;
}

const REASONS: Record<SectionItemRefusal | 'crossing', LocalizationKey> = {
	fixed: 'The section does not allow items to be added or deleted.',
	locked: 'A locked content control does not allow this.',
	last: 'A repeating section keeps at least one item.',
	merged: 'A merged cell runs past these rows.',
	table: 'The rows of this table cannot be changed.',
	nested: 'The table in the same cell does not allow this.',
	drawing: 'The item holds a drawing that cannot be copied.',
	data: 'The data bound to this section cannot be kept in step.',
	crossing: 'Select whole paragraphs or rows of one story.',
};

/** The blocks `view` edits, one for each node of its document, and the model they are part of. */
function storyOf(view: EditorView, host: RepeatingSectionsHost) {
	const model = host.model();
	const { doc } = view.state;
	const body = host.bodyView?.() === view;
	if (body && model.blocks.length === doc.childCount) return { model, blocks: model.blocks, body };
	return { model, blocks: host.tools.docToModel(doc, { ...model, blocks: [] }).blocks, body };
}

/** A selection in paragraph `id`, or undefined when the document no longer has it. */
function selectionIn(doc: ProseMirrorNode, id: string): Selection | undefined {
	let found: Selection | undefined;
	doc.descendants((node, pos) => {
		if (!found && node.type === schema.nodes.paragraph && node.attrs.id === id)
			found = TextSelection.create(doc, pos + 1);
		return !found && !node.isTextblock;
	});
	return found;
}

/** `node` with each copied table marked with the one its structure comes from. */
function withSources(node: ProseMirrorNode, tables: ReadonlyMap<string, string>): ProseMirrorNode {
	if (node.isTextblock || node.isLeaf || !tables.size) return node;
	const children: ProseMirrorNode[] = [];
	node.forEach((child) => children.push(withSources(child, tables)));
	const copiedFrom = node.type === schema.nodes.table && tables.get(String(node.attrs.id));
	return node.type.create(
		copiedFrom ? { ...node.attrs, copiedFrom } : node.attrs,
		children,
		node.marks,
	);
}

/** Gives the nodes in `before`, from `start` on, the attributes they have in `after`; false when more differs. */
function setAttributes(
	tr: Transaction,
	before: ProseMirrorNode,
	after: ProseMirrorNode,
	start: number,
): boolean {
	if (before === after) return true;
	if (before.isTextblock) return before.content.eq(after.content);
	if (before.childCount !== after.childCount) return false;
	let same = true;
	before.forEach((node, offset, index) => {
		const next = after.child(index);
		same &&= node.type === next.type;
		if (!same || node === next) return;
		for (const [name, value] of Object.entries(next.attrs))
			if (JSON.stringify(node.attrs[name]) !== JSON.stringify(value))
				tr.setNodeAttribute(start + offset, name, value);
		same = setAttributes(tr, node, next, start + offset + 1);
	});
	return same;
}

/** Shows `next` in place of `before` as one undo step, with the caret at paragraph `focus`. */
function show(
	view: EditorView,
	story: ReturnType<typeof storyOf>,
	next: DocumentModel,
	focus: string | undefined,
	host: RepeatingSectionsHost,
	tables: ReadonlyMap<string, string> = new Map(),
	/** An item added or deleted: no revision is recorded, and these comments go with the copy. */
	item?: { comments: string[] },
): boolean {
	const { state } = view;
	const before: readonly Block[] = story.blocks;
	const { blocks } = next;
	const least = Math.min(before.length, blocks.length);
	let start = 0;
	while (start < least && before[start] === blocks[start]) start++;
	let end = 0;
	while (end < least - start && before.at(-1 - end) === blocks.at(-1 - end)) end++;
	const converted = host.tools.modelToDoc(next);
	const nodes: ProseMirrorNode[] = [];
	for (let i = 0; i < start; i++) nodes.push(state.doc.child(i));
	for (let i = start; i < blocks.length - end; i++)
		nodes.push(withSources(converted.child(i), tables));
	for (let i = before.length - end; i < before.length; i++) nodes.push(state.doc.child(i));
	const attrs = {
		...state.doc.attrs,
		...(next.footnotes !== story.model.footnotes || next.endnotes !== story.model.endnotes
			? { noteParts: converted.attrs.noteParts }
			: {}),
	};
	const after = state.doc.type.create(attrs, Fragment.from(nodes));
	// Controls put around blocks change attributes only. Replacing the blocks would delete the
	// bookmarks in them, and undoing that would take back what a co-author typed there meanwhile.
	const wrapped = state.tr;
	const tr = closeHistory(
		setAttributes(wrapped, state.doc, after, 0) ? wrapped : host.tools.editTo(state, after),
	);
	if (!tr.docChanged) return false;
	if (story.body) host.tools.recordIncomingModel(tr, next);
	let caret: number | undefined;
	tr.doc.descendants((node, pos) => {
		if (caret === undefined && node.type === schema.nodes.paragraph && node.attrs.id === focus)
			caret = pos + 1;
		return caret === undefined && !node.isTextblock;
	});
	if (caret !== undefined) tr.setSelection(TextSelection.create(tr.doc, caret));
	// Controls put around blocks move nothing: the selection stays.
	else if (tr.doc.content.size === state.doc.content.size)
		tr.setSelection(Selection.fromJSON(tr.doc, state.selection.toJSON()));
	if (item) tr.setMeta(UNRECORDED_META, true).setMeta(COPIED_COMMENTS_META, item.comments);
	const history = wordYjsPluginKey.getState(state);
	history?.stopCapturing();
	view.dispatch(
		tr
			.setMeta(CONTROL_EDIT_META, item ? true : NEW_CONTROL)
			.setMeta(RESTRUCTURE_TABLE_META, true)
			.scrollIntoView(),
	);
	history?.stopCapturing();
	if (view.state.doc !== state.doc) return true;
	showProtectionNotice(
		view,
		translate(host.locale, 'Editing is restricted by document protection'),
	);
	return false;
}

/**
 * Adds an item before or after the one around paragraph `target`, or deletes it. The paragraph is
 * the one at the caret when the command was given: the caret can move, and a co-author can change
 * the document, while this module and the section's data are read.
 */
export async function editRepeatingItem(
	view: EditorView,
	host: RepeatingSectionsHost,
	edit: SectionItemEdit,
	target: string,
): Promise<boolean> {
	const refuse = (reason: LocalizationKey) => {
		showProtectionNotice(view, translate(host.locale, reason));
		return false;
	};
	const { editSectionItem, placeholderPicture, placeholderPicturePng, sectionDataLimits } =
		await loadRepeatingSections();
	const dataLimits = await sectionDataLimits(host.loadedModel?.() ?? host.model());
	if (view.isDestroyed || !view.editable) return false;
	const selection = selectionIn(view.state.doc, target);
	const item = selection && host.tools.repeatingItemAt({ selection });
	if (!item) return false;
	// Word records no revision of an added or deleted item: where every change must be recorded,
	// nobody could review or reject it.
	if (host.forcesTracking?.() || forcesTrackChanges(host.model().protection))
		return refuse('Turn off Track Changes to add or delete items.');
	if (item.lockedTable) return refuse('The rows of this table cannot be changed.');
	const story = storyOf(view, host);
	const partName = host.newMediaPartName('image/png');
	const special = Object.values(story.model.footnoteSeparators ?? {});
	const result = editSectionItem(story.model, story.blocks, target, edit, {
		body: story.body,
		dataLimits,
		...(isSharedDocument(view.state) && { newNoteId: sharedNoteId }),
		placeholderPicture: placeholderPicture(partName),
		reservedNoteIds: special.flatMap((note) => (note ? [note.id] : [])),
		// Two people adding an item at once must not give their paragraphs the same ids.
		copySuffix: `-item${Math.random().toString(36).slice(2, 10)}`,
	});
	if (!result) return false;
	if (typeof result === 'string') return refuse(REASONS[result]);
	const { blocks, footnotes, endnotes, focus, copiedTables, copiedComments = [] } = result;
	if (JSON.stringify(blocks).includes(partName))
		host.stage(partName, { bytes: placeholderPicturePng(), contentType: 'image/png' });
	const next = {
		...story.model,
		blocks,
		...(footnotes && { footnotes }),
		...(endnotes && { endnotes }),
	};
	const shown = show(view, story, next, focus, host, copiedTables, {
		comments: copiedComments,
	});
	host.tools.focusView(view);
	if (shown && host.recordsChanges?.())
		showProtectionNotice(
			view,
			translate(host.locale, 'Track Changes does not record added or deleted items.'),
		);
	return shown;
}

/** Insert > Content control > Repeating section: around the selected paragraphs or table rows. */
export async function wrapInRepeatingSection(
	view: EditorView,
	host: RepeatingSectionsHost,
): Promise<boolean> {
	const refuse = (reason: LocalizationKey) => {
		showProtectionNotice(view, translate(host.locale, reason));
		return false;
	};
	const { insertRepeatingSection } = await loadRepeatingSections();
	if (view.isDestroyed || !view.editable) return false;
	if (host.recordsChanges?.()) return refuse('Turn off Track Changes to insert this control.');
	const story = storyOf(view, host);
	const { from, to, ranges } = view.state.selection;
	// Only the first of several ranges would go in the section.
	if (ranges.length > 1) return refuse('A content control cannot be inserted here.');
	const focus = host.tools.paragraphIdAt(view.state, from);
	// A cell selection starts before its first paragraph and ends after its last.
	const ids: string[] = [];
	view.state.doc.nodesBetween(from, Math.max(to, from + 1), (node) => {
		if (node.type === schema.nodes.paragraph) ids.push(String(node.attrs.id));
		return !node.isTextblock;
	});
	const first = ids[0] ?? focus;
	const blocks = insertRepeatingSection(story.model, story.blocks, first, ids.at(-1) ?? first);
	if (!blocks) return false;
	if (typeof blocks === 'string') return refuse(REASONS[blocks]);
	const shown = show(view, story, { ...story.model, blocks }, undefined, host);
	host.tools.focusView(view);
	return shown;
}

/** Insert > Content control > Picture: the placeholder picture, or around the selected picture. */
export async function insertPictureControl(
	view: EditorView,
	host: RepeatingSectionsHost,
): Promise<boolean> {
	const { newPictureControl, placeholderPicture, placeholderPicturePng } =
		await loadRepeatingSections();
	if (view.isDestroyed || !view.editable) return false;
	const { state } = view;
	const { selection } = state;
	const place = placeForControl(state);
	const selected = selection instanceof NodeSelection ? selection.node : undefined;
	const held = controlsOf(selected);
	const around =
		selected?.type === schema.nodes.image &&
		selected.attrs.partName &&
		held.at(-1)?.kind !== 'picture';
	// A picture control holds no other control, so it goes inside those the picture is in.
	if (
		!place ||
		(around
			? held.length > place.chain.length
			: !place.overPlaceholder && deletesLocked(state, place.from, place.to))
	) {
		showProtectionNotice(
			view,
			translate(host.locale, 'A content control cannot be inserted here.'),
		);
		return false;
	}
	const { from, to, chain } = place;
	const tr = closeHistory(state.tr);
	let placed: string | undefined;
	if (selected && around) {
		const contentControl = newPictureControl(storyOf(view, host).model, false);
		const { format } = withControls(selected, [...chain, contentControl]).attrs;
		// Not the picture again: a bookmark or a comment around it would go with the old one.
		tr.setNodeAttribute(selection.from, 'format', format);
		tr.setSelection(NodeSelection.create(tr.doc, selection.from)).setMeta(
			CONTROL_EDIT_META,
			NEW_CONTROL,
		);
	} else {
		const partName = host.newMediaPartName('image/png');
		const { relId, contentType, widthPx, heightPx } = placeholderPicture(partName);
		host.stage(partName, { bytes: placeholderPicturePng(), contentType });
		const contentControl = newPictureControl(storyOf(view, host).model, true);
		const node = withControls(
			schema.nodes.image.create({ relId, partName, contentType, widthPx, heightPx }),
			[...chain, contentControl],
		);
		if (place.overPlaceholder)
			swapInline(tr, from, to, node).setMeta(CONTROL_EDIT_META, NEW_CONTROL);
		else tr.replaceSelectionWith(node, false);
		placed = partName;
	}
	view.dispatch(tr.scrollIntoView());
	// Selected once it is in place: while changes are tracked the insertion moves the selection on.
	view.state.doc.descendants((node, pos) => {
		if (placed && node.attrs.partName === placed)
			view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
	});
	host.tools.focusView(view);
	if (view.state.doc !== state.doc) return true;
	showProtectionNotice(view, translate(host.locale, 'A content control cannot be inserted here.'));
	return false;
}
