// Choosing a building block for a building block gallery content control (`w:docPartList`): the
// list of what its gallery and category hold, and the chosen entry put in the control as one undo
// step. Loaded on first use.
import {
	type ContentControl,
	type DocumentModel,
	type GlossaryEntry,
	type GlossaryEntryContent,
	type PendingMediaPart,
} from 'ooxml-core/docx';
import {
	anchorStartNames,
	canReplaceControl,
	commentsOnAll,
	CONTROL_EDIT_META,
	editRestrictionKey,
	everyControlSpan,
	limitedSlice,
	loadRepeatingSections,
	RESTRUCTURE_TABLE_META,
	storedAnchors,
	swapInline,
	wordYjsPluginKey,
	type ControlSpan,
	type RepeatingSections,
	type TextAnchor,
} from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { Selection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { copyListedEntry, entryCopyOptions, withoutOutsideFields } from './glossary-copy';
import { translate, type EditorLocale, type LocalizationKey } from './localization';
import { readableParagraph } from './model-adapter';
import { PARTIAL_ENTRY, showProtectionNotice } from './protection-notice';
import { schema } from './schema';

/** What the editor has loaded already, handed over as `RepeatingSectionTools` are. */
export interface GalleryControlHost {
	model(): DocumentModel;
	/** Building blocks the host shares between documents. */
	sharedGlossary(): readonly GlossaryEntry[];
	recordsChanges(): boolean;
	liveModel(): DocumentModel;
	reportError(error: Error): void;
	loadedModel?(): DocumentModel | undefined;
	bodyView?(): EditorView | undefined;
	newMediaPartName(contentType: string): string;
	stage(partName: string, part: PendingMediaPart): void;
	locale: EditorLocale;
	tools: {
		galleryControlAt: typeof import('./repeating-item-state').galleryControlAt;
		modelToDoc: typeof import('./model-adapter').modelToDoc;
		focusView: typeof import('./focus-view').focusView;
		openListPopover: typeof import('./ribbon-popover').openListPopover;
	};
}

let copies = 0;

/** What the list opens under: the caret Print Layout draws, else the text at the caret. */
function anchorOf(view: EditorView): HTMLElement {
	const root = view.dom.getRootNode() as Document | ShadowRoot;
	const caret = root.querySelector<HTMLElement>('.dve-print-caret, .dve-print-selection');
	if (caret?.isConnected && caret.getClientRects().length) return caret;
	const { node } = view.domAtPos(view.state.selection.from);
	const element = node instanceof HTMLElement ? node : node.parentElement;
	return element?.closest<HTMLElement>('[data-sdt], p') ?? view.dom;
}

/** Offers the building blocks of the gallery control at the selection, and inserts the chosen one. */
export async function chooseBuildingBlock(
	view: EditorView,
	host: GalleryControlHost,
): Promise<void> {
	const core = await loadRepeatingSections();
	if (view.isDestroyed || !view.editable) return;
	const refuse = (reason: LocalizationKey) =>
		showProtectionNotice(view, translate(host.locale, reason));
	const { state } = view;
	const span = host.tools.galleryControlAt(state);
	if (!span) return;
	if (!canReplaceControl(state, span))
		return refuse('A locked content control does not allow this.');
	const entries = core.galleryEntries(
		span.control,
		host.model().glossary ?? [],
		host.sharedGlossary(),
	);
	if (!entries.length)
		return refuse('This gallery has no building blocks. Add some with Insert > Quick Parts.');
	const { id } = span.control;
	host.tools.openListPopover(
		anchorOf(view),
		entries.map((entry) => entry.name),
		-1,
		false,
		(_name, index) => {
			const entry = entries[index]!;
			const insert = (whole?: WholeEntry) => {
				// A co-author can have changed the document while the list was open.
				const now = view.isDestroyed ? undefined : host.tools.galleryControlAt(view.state);
				if (view.editable && now?.control.id === id) {
					const result = insertInControl(view, host, core, now, entry, whole);
					if (typeof result === 'string') refuse(result);
					else if (result) refuse(PARTIAL_ENTRY);
				}
				host.tools.focusView(view);
			};
			if (!entry.partial) return insert();
			void readWhole(host, entry)
				.catch(() => undefined)
				.then(insert)
				.catch(host.reportError);
		},
		() => {
			host.tools.focusView(view);
			return true;
		},
	);
}

/** An entry's own parts, and the module that puts them in the document. */
interface WholeEntry {
	content: GlossaryEntryContent;
	parts: typeof import('./glossary-entry-parts');
}
async function readWhole(
	host: GalleryControlHost,
	entry: GlossaryEntry,
): Promise<WholeEntry | undefined> {
	const parts = await import('./glossary-entry-parts');
	const content = await parts.entryContent(host, entry);
	return content && { content, parts };
}

interface Range {
	id: string;
	from: number;
	to: number;
	fromPrevious?: true;
	toNext?: true;
	startsOutside?: true;
}

/**
 * Puts the bookmarks and editable ranges of the blocks `from` to `to` of `before` around the blocks
 * `tr` put in their place: one around all of them is around all of the new ones, an edge of one that
 * reaches outside goes to the nearest end, and one inside them goes with its text. The entry's own
 * are left out, as those of pasted text are.
 */
function carryRanges(tr: Transaction, before: ProseMirrorNode, from: number, to: number): void {
	const inside = (doc: ProseMirrorNode, start: number, end: number) => {
		const found: { node: ProseMirrorNode; pos: number }[] = [];
		doc.nodesBetween(start, end, (node, pos) => {
			if (node.isTextblock) found.push({ node, pos });
			return !node.isTextblock;
		});
		return found;
	};
	const old = inside(before, from, to);
	const now = inside(tr.doc, from, to + tr.doc.content.size - before.content.size);
	const [first, last] = [old[0]!.node, old.at(-1)!.node];

	const edges = old.flatMap(({ node }) =>
		storedAnchors(node.attrs.bookmarkAnchors).map((anchor) => ({
			anchor,
			atStart: node === first && anchor.offset === 0,
			atEnd: node === last && anchor.offset >= node.content.size,
		})),
	);
	const [starts, ends]: TextAnchor[][] = [[], []];
	for (const { anchor, atStart, atEnd } of edges) {
		const other = edges.find(
			(edge) => edge.anchor.name === anchor.name && edge.anchor.edge !== anchor.edge,
		);
		const start = anchor.edge === 'start';
		if (other && !(start ? atStart && other.atEnd : atEnd && other.atStart)) continue;
		if (start ? atStart : !atEnd) starts!.push({ ...anchor, offset: 0 });
		else ends!.push({ ...anchor, offset: now.at(-1)!.node.content.size });
	}

	const everywhere = ((readableParagraph(first.attrs).permissions ?? []) as Range[]).flatMap(
		(range) => {
			const end = ((readableParagraph(last.attrs).permissions ?? []) as Range[]).find(
				({ id }) => id === range.id,
			);
			return (range.from === 0 || range.fromPrevious) &&
				end &&
				(end.to >= last.content.size || end.toNext)
				? [{ range, end }]
				: [];
		},
	);
	for (const [index, { node, pos }] of now.entries()) {
		const anchors = [...(index === 0 ? starts! : []), ...(index === now.length - 1 ? ends! : [])];
		const { size } = node.content;
		const permissions = everywhere.map(({ range, end }): Range => {
			const { fromPrevious, toNext: _next, startsOutside, ...rest } = range;
			return {
				...rest,
				from: 0,
				to: size,
				...((index > 0 || fromPrevious) && { fromPrevious: true }),
				...(index === 0 && startsOutside && { startsOutside: true }),
				...((index < now.length - 1 || end.toNext) && { toNext: true }),
			};
		});
		tr.setNodeAttribute(pos, 'bookmarkAnchors', anchors.length ? anchors : null);
		tr.setNodeAttribute(pos, 'bookmarks', anchorStartNames(anchors));
		tr.setNodeAttribute(pos, 'permissions', permissions.length ? permissions : null);
	}
	// The editable ranges are read again: those of the replaced blocks went with them.
	if (everywhere.length) tr.setMeta(editRestrictionKey, 'reset');
}

/**
 * Replaces what the control `span` holds by a copy of `entry`, with its own parts when they were
 * read. Returns why it cannot, or whether something of the entry was left out.
 */
function insertInControl(
	view: EditorView,
	host: GalleryControlHost,
	core: RepeatingSections,
	span: ControlSpan,
	entry: GlossaryEntry,
	whole?: WholeEntry,
): LocalizationKey | boolean {
	const { state } = view;
	const { doc } = state;
	if (!canReplaceControl(state, span)) return 'A locked content control does not allow this.';
	const { showingPlaceholder: _shown, ...control } = span.control;
	const outer = span.outer ?? [];
	const $from = doc.resolve(span.from);
	const single = entry.blocks.length === 1 && entry.blocks[0]!.type === 'paragraph';
	const inline = span.level === 'inline' && single;
	const alone =
		span.level === 'inline' && $from.parent.content.size === span.to - span.from && !outer.length;
	// Paragraphs and tables cannot stand in a line of text: the control then goes around them.
	if (span.level === 'inline' && !single && !alone)
		return 'A building block of several paragraphs needs a content control that fills its paragraph.';
	if (!inline && host.recordsChanges())
		return 'Turn off Track Changes to insert this building block.';

	// Around a cell, the table is written again. Anywhere else in a merged or nested table, a cell
	// keeps its paragraphs (`tableStructureGuardPlugin`).
	const inTable = Array.from({ length: $from.depth }, (_, depth) => $from.node(depth + 1)).filter(
		({ type, attrs }) => type === schema.nodes.table && attrs.structureEditable === false,
	);
	const fixed =
		span.level === 'cell' ? inTable.some(({ attrs }) => !attrs.restructurable) : inTable.length > 0;
	const replacesOne = span.level === 'inline' || $from.nodeAfter!.nodeSize === span.to - span.from;
	if (fixed && !inline && (span.level === 'cell' || !single || !replacesOne))
		return 'The rows of this table cannot be changed.';

	/** The first and last block replaced. */
	const [first, last] =
		span.level === 'inline'
			? [$from.parent, $from.parent]
			: span.level === 'cell'
				? [$from.nodeAfter!.firstChild!, $from.nodeAfter!.lastChild!]
				: [$from.nodeAfter!, doc.resolve(span.to).nodeBefore!];
	const around: ContentControl[] =
		span.level === 'cell'
			? []
			: span.level === 'block'
				? [...(first.attrs.outerContentControls ?? []), control]
				: inline
					? [...outer, control]
					: [
							...(first.attrs.contentControl
								? [...(first.attrs.outerContentControls ?? []), first.attrs.contentControl]
								: []),
							{ ...control, level: 'block' },
						];
	const used = new Set(everyControlSpan(doc).map((other) => other.control.id));
	const prefix = `bb${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}-${copies++}-`;
	let reduced = false;
	const onReduced = () => {
		reduced = true;
	};
	const options = entryCopyOptions(view, host.model(), inline, onReduced);
	const placed = whole?.parts.placeEntry(view, host, whole.content, prefix, options);
	const copy = placed ?? copyListedEntry(entry, prefix, host.liveModel(), doc, options);
	const blocks = core.blocksInControls(copy.blocks, around, inline, used);
	let content: Fragment;
	try {
		content = withoutOutsideFields(
			host.tools.modelToDoc({ ...host.model(), blocks }).content,
			onReduced,
		);
	} catch {
		// A shared entry another editor version wrote may not fit this schema; nothing is inserted.
		return 'A content control cannot be inserted here.';
	}
	// An entry holds whatever formatting it was saved with, so protection takes it as pasted.
	content = limitedSlice(state, new Slice(content, 0, 0)).content;
	const tr = closeHistory(state.tr);
	let end: number;
	if (inline) {
		const nodes = content.firstChild!.content;
		swapInline(tr, span.from, span.to, nodes);
		end = span.from + nodes.size;
	} else {
		const nodes: ProseMirrorNode[] = [];
		content.forEach((node) => nodes.push(node));
		const final = nodes.at(-1)!;
		// A section ends at a paragraph by its id, and a story or cell ends with a paragraph.
		if (final.type === schema.nodes.paragraph)
			nodes[nodes.length - 1] = final.type.create(
				{ ...final.attrs, id: last.attrs.id },
				final.content,
			);
		else if (last.type === schema.nodes.paragraph) {
			const attrs = { ...last.attrs, contentControl: null, outerContentControls: null };
			const [outside] = around.slice(-2, -1);
			if (outside)
				Object.assign(attrs, {
					contentControl: outside,
					outerContentControls: around.length > 2 ? around.slice(0, -2) : null,
				});
			nodes.push(schema.nodes.paragraph!.create(attrs));
		}
		const [from, to] =
			span.level === 'inline'
				? [$from.before(), $from.after()]
				: span.level === 'cell'
					? [span.from + 1, span.to - 1]
					: [span.from, span.to];
		const comments = commentsOnAll(doc, from, to);
		tr.replaceWith(from, to, nodes);
		carryRanges(tr, doc, from, to);
		if (span.level === 'cell') tr.setNodeAttribute(span.from, 'contentControl', control);
		end = from + nodes.reduce((size, node) => size + node.nodeSize, 0) - 1;
		for (const mark of comments) tr.addMark(from, end, mark);
	}
	tr.setSelection(Selection.near(tr.doc.resolve(end), -1));
	if (placed) whole!.parts.addEntryParts(tr, host, placed);
	const history = wordYjsPluginKey.getState(state);
	history?.stopCapturing();
	if (span.level === 'cell') tr.setMeta(RESTRUCTURE_TABLE_META, true);
	view.dispatch(tr.setMeta(CONTROL_EDIT_META, true).scrollIntoView());
	history?.stopCapturing();
	return view.state.doc === doc
		? 'Editing is restricted by document protection'
		: copy.partial || reduced;
}
