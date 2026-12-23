import {
	glossaryEntryKey,
	documentPropertyChoice,
	documentPropertyControl,
	documentPropertyValue,
	type Block,
	type DocumentModel,
	type DocumentPropertyId,
	type GlossaryEntry,
	type GlossaryEntryContent,
} from 'ooxml-core/docx';
import { everyControlSpan, insertBoundControl, limitedSlice } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { Fragment, Slice } from 'prosemirror-model';
import { Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { PARTIAL_ENTRY, showProtectionNotice } from './protection-notice';
import { focusView } from './focus-view';
import { docToModel, modelToDoc } from './model-adapter';
import { copyListedEntry, entryCopyOptions, withoutOutsideFields } from './glossary-copy';
import type { GlossaryPartsHost } from './glossary-entry-parts';
import type { EditorLocale } from './localization';
import './locales/insert-parts-translations';
import { translate } from './localization';
import type { QuickPartCommand } from './ribbon-action';

let counter = 0;

/**
 * Quick Parts > Document Property: a control bound to the property, showing its value (or, while
 * the property is empty, its name in brackets) and saved back to the document's property part.
 */
export function insertDocumentProperty(
	view: EditorView,
	model: DocumentModel,
	id: DocumentPropertyId,
	locale: EditorLocale,
): boolean {
	if (!view.editable) return false;
	const used = new Set(everyControlSpan(view.state.doc).map((span) => span.control.id));
	const label = translate(
		locale,
		(documentPropertyChoice(id)?.label ?? id) as Parameters<typeof translate>[1],
	);
	const made = documentPropertyControl(id, used, label);
	const choice = documentPropertyChoice(id);
	if (!made || !choice) return false;
	const tr = insertBoundControl(
		view.state,
		{ ...made.control, alias: label, tag: choice.label },
		documentPropertyValue(model, id),
		`[${label}]`,
	);
	if (!tr) return false;
	const { doc } = view.state;
	view.dispatch(closeHistory(tr).scrollIntoView());
	// The document's protection can refuse it.
	return view.state.doc !== doc;
}

/**
 * Inserts a glossary entry at the selection. A one-paragraph entry goes in as text at the cursor,
 * as Word inserts such a building block; a longer one goes in as paragraphs. `whole` brings the
 * entry's pictures, link targets, notes and comments ({@link insertWholeEntry}).
 */
export function insertGlossaryEntry(
	view: EditorView,
	model: DocumentModel,
	entry: GlossaryEntry,
	locale?: EditorLocale,
	whole?: WholeEntry,
): boolean {
	if (!view.editable || !entry.blocks.length) return false;
	const prefix = `qp${Date.now().toString(36)}-${counter++}-`;
	const asText = entry.blocks.length === 1 && entry.blocks[0]!.type === 'paragraph';
	let reduced = false;
	const onReduced = () => {
		reduced = true;
	};
	const options = entryCopyOptions(view, model, asText, onReduced);
	const placed = whole?.parts.placeEntry(view, whole.host, whole.content, prefix, options);
	const { blocks, partial } =
		placed ?? copyListedEntry(entry, prefix, model, view.state.doc, options);
	let content: Fragment;
	try {
		content = withoutOutsideFields(modelToDoc({ ...model, blocks }).content, onReduced);
	} catch {
		// A shared entry another editor version wrote may not fit this schema; nothing is inserted.
		return false;
	}
	const single = content.childCount === 1 && content.firstChild?.type.name === 'paragraph';
	const depth = single ? 1 : 0;
	// An entry holds whatever formatting it was saved with, so protection takes it as pasted.
	const slice = limitedSlice(view.state, new Slice(content, depth, depth));
	const { doc } = view.state;
	const tr = closeHistory(view.state.tr.replaceSelection(slice));
	if (placed) whole!.parts.addEntryParts(tr, whole!.host, placed);
	view.dispatch(tr.scrollIntoView());
	if (locale && (partial || reduced) && !view.state.doc.eq(doc))
		showProtectionNotice(view, translate(locale, PARTIAL_ENTRY));
	return true;
}

/** An entry's own parts, and the module that puts them in the document of `host`. */
interface WholeEntry {
	host: GlossaryPartsHost;
	content: GlossaryEntryContent;
	parts: typeof import('./glossary-entry-parts');
}

/** {@link insertGlossaryEntry} with what the entry's part of the file keeps beside its text. */
export async function insertWholeEntry(
	view: EditorView,
	host: GlossaryPartsHost,
	entry: GlossaryEntry,
	locale: EditorLocale,
): Promise<boolean> {
	let whole: WholeEntry | undefined;
	if (entry.partial) {
		const { selection } = view.state;
		const parts = await import('./glossary-entry-parts');
		const content = await parts.entryContent(host, entry);
		whole = content && { host, content, parts };
		if (view.isDestroyed) return false;
		// What the person selected meanwhile is not what they chose to replace: only its caret counts.
		// The same content is the same selection, which a co-author's edit before it can have moved.
		const now = view.state;
		if (!now.selection.content().eq(selection.content()))
			view.dispatch(now.tr.setSelection(Selection.near(now.selection.$head)));
	}
	return insertGlossaryEntry(view, host.model(), entry, locale, whole);
}

/** The selected content as model blocks (for saving it to a gallery), or undefined when it is empty. */
export function selectionBlocks(view: EditorView, model: DocumentModel): Block[] | undefined {
	const { selection } = view.state;
	if (selection.empty) return undefined;
	try {
		const slice = selection.content();
		const doc = view.state.doc.type.create(view.state.doc.attrs, Fragment.from(slice.content));
		const blocks = docToModel(doc, model).blocks;
		return blocks.length ? blocks : undefined;
	} catch {
		return undefined;
	}
}

/** Insert > Quick Parts: a document property or a gallery entry, at the selection. */
export async function runQuickPart(
	view: EditorView,
	host: GlossaryPartsHost,
	command: QuickPartCommand,
	locale: EditorLocale,
	shared: readonly GlossaryEntry[] = [],
): Promise<void> {
	if (command.kind === 'property') {
		if (!insertDocumentProperty(view, host.model(), command.id, locale))
			showProtectionNotice(view, translate(locale, 'A content control cannot be inserted here.'));
	} else {
		const source = command.shared ? shared : (host.model().glossary ?? []);
		const entry = source.filter((item) => glossaryEntryKey(item) === command.key)[command.nth ?? 0];
		if (entry) await insertWholeEntry(view, host, entry, locale);
	}
	focusView(view);
}
