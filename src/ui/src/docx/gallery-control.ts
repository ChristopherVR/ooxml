// Choosing a building block for a building block gallery content control (`w:docPartList`): the
// list of what its gallery and category hold, and the chosen entry put in the control as one undo
// step. Loaded on first use.
import {
	glossaryBlocksCopy,
	type ContentControl,
	type DocumentModel,
	type GlossaryEntry,
} from 'ooxml-core/docx';
import {
	canReplaceControl,
	CONTROL_EDIT_META,
	everyControlSpan,
	limitedSlice,
	loadRepeatingSections,
	RESTRUCTURE_TABLE_META,
	wordYjsPluginKey,
	type ControlSpan,
	type RepeatingSections,
} from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { translate, type EditorLocale, type LocalizationKey } from './localization';
import { showProtectionNotice } from './protection-notice';
import { schema } from './schema';

/** What the editor has loaded already, handed over as `RepeatingSectionTools` are. */
export interface GalleryControlHost {
	model(): DocumentModel;
	/** Building blocks the host shares between documents. */
	sharedGlossary(): readonly GlossaryEntry[];
	recordsChanges(): boolean;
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
			// A co-author can have changed the document while the list was open.
			const now = host.tools.galleryControlAt(view.state);
			if (!view.isDestroyed && view.editable && now?.control.id === id) {
				const refused = insertInControl(view, host, core, now, entries[index]!);
				if (refused) refuse(refused);
			}
			host.tools.focusView(view);
		},
		() => {
			host.tools.focusView(view);
			return true;
		},
	);
}

/** Replaces what the control `span` holds by a copy of `entry`; returns why it cannot. */
function insertInControl(
	view: EditorView,
	host: GalleryControlHost,
	core: RepeatingSections,
	span: ControlSpan,
	entry: GlossaryEntry,
): LocalizationKey | undefined {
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

	// A cell that takes other paragraphs has its table written again.
	for (let depth = $from.depth; span.level === 'cell' && depth > 0; depth--) {
		const { type, attrs } = $from.node(depth);
		if (type === schema.nodes.table && attrs.structureEditable === false && !attrs.restructurable)
			return 'The rows of this table cannot be changed.';
	}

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
	const blocks = core.blocksInControls(
		glossaryBlocksCopy(entry.blocks, prefix),
		around,
		inline,
		used,
	);
	let content: Fragment;
	try {
		content = host.tools.modelToDoc({ ...host.model(), blocks }).content;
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
		tr.replaceWith(span.from, span.to, nodes);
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
		tr.replaceWith(from, to, nodes);
		if (span.level === 'cell') tr.setNodeAttribute(span.from, 'contentControl', control);
		end = from + nodes.reduce((size, node) => size + node.nodeSize, 0) - 1;
	}
	tr.setSelection(Selection.near(tr.doc.resolve(end), -1));
	const history = wordYjsPluginKey.getState(state);
	history?.stopCapturing();
	if (span.level === 'cell') tr.setMeta(RESTRUCTURE_TABLE_META, true);
	view.dispatch(tr.setMeta(CONTROL_EDIT_META, true).scrollIntoView());
	history?.stopCapturing();
	return view.state.doc === doc ? 'Editing is restricted by document protection' : undefined;
}
