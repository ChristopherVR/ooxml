// Shows a later version of the open file as a change made by others: only what differs changes in
// the document on screen, outside the user's undo history, and the package behind it (styles,
// lists, notes, headers, pictures, relationships) becomes the version's, so the next save writes
// both people's work.
import { imageContentType } from 'ooxml-core/drawingml';
import { deepEqual, renameBlocks, type Block, type DocumentModel } from 'ooxml-core/docx';
import {
	CARRIES_ANCHORS_META,
	CONTROL_EDIT_META,
	staleTextblocks,
	trackChangesPluginKey,
} from 'ooxml-core/docx/ui';
import { DocAttrStep, type Step } from 'prosemirror-transform';
import { recordIncomingModel, sameAttr } from '../apply-model';
import { BOOKMARK_ANCHORS } from '../bookmark-anchors';
import type { EditorCore, LoadedDocument } from '../editor-core';
import { withForcedTracking } from '../forced-tracking';
import { modelToDoc } from '../model-adapter';
import { othersChangesKey } from '../others-changes';
import { namesFor, pairNodes } from './blocks';
import {
	changedByOthers,
	changedParts,
	hasHistory,
	isHistoryStale,
	withoutHistory,
} from './history';
import { keepPlace } from './keep-place';
import { Others } from './others';
import { receivedIn } from './received';
import { changeTo } from './steps';

export interface ShownVersion {
	readonly bytes: Uint8Array;
	/** `bytes` hold edits of this user that the stored file does not have. */
	readonly hasUnsaved: boolean;
}

export interface ShowOptions {
	core: EditorCore;
	version: ShownVersion;
	/** The document as this user has it, as a save would write it now. */
	mine(): Promise<Uint8Array>;
	read(bytes: Uint8Array): Promise<LoadedDocument>;
	/** Throws when the document was edited or replaced since. Runs in the task that shows it. */
	check(): void;
	/** Shows the version in place of the open content: right for every file, but undo starts afresh. */
	replace(): Promise<void>;
}

/**
 * How it was shown: by steps, by steps with no undo of what was before, or by replacing it.
 * `unchanged`: it says nothing new, at most the document properties differ.
 */
export type Shown = 'steps' | 'restarted' | 'replaced' | 'unchanged';
/** Nobody sees these change in the document. */
const PROPERTIES = new Set(['properties', 'packageProperties', 'packageInformation']);

let serial = 0;

export async function showVersion(options: ShowOptions): Promise<Shown> {
	const { core, version, check } = options;
	const [session, opened] = await Promise.all([
		options.read(version.bytes),
		core.loaded?.save().catch(() => undefined),
	]);
	check();
	const parts = opened && changedParts(opened, version.bytes);
	// The macros, and what the file is, belong to loading a document.
	const isAnotherKind =
		[...(parts ?? [])].some((name) => /vbaProject|vbaData/i.test(name)) ||
		core.loaded?.packageExtension !== session.packageExtension ||
		!!core.loaded?.vba?.hasProject !== !!session.vba?.hasProject ||
		!deepEqual(core.model.signatures, session.model.signatures);
	if (isAnotherKind) {
		await options.replace();
		return 'replaced';
	}
	const bytes = hasHistory(core.view!.state) ? await options.mine() : undefined;
	const mine = bytes && { bytes, doc: modelToDoc((await options.read(bytes)).model) };
	check();
	const shown = apply(core, session, version, mine, parts);
	if (shown) return shown;
	await options.replace();
	return 'replaced';
}

/** False when the version cannot be shown by steps: nothing changed then. */
function apply(
	core: EditorCore,
	session: LoadedDocument,
	version: ShownVersion,
	mine: { bytes: Uint8Array; doc: ReturnType<typeof modelToDoc> } | undefined,
	parts: Set<string> | undefined,
): Shown | false {
	const view = core.view!;
	const { state } = view;
	const read = modelToDoc(session.model);
	const pairs = pairNodes(state.doc, read);
	renameBlocks(session.model, namesFor(session.model, state.doc, read, pairs, `~${++serial}`));
	let model = withKnown(core.model, session.model);
	if (core.viewOptions.customization.forceTrackChanges) model = withForcedTracking(model);
	const next = modelToDoc(model);
	const { tr } = state;
	let others: Others | undefined;
	try {
		changeTo(tr, next, pairs);
		if (!tr.doc.eq(next) && !isSame(tr.doc, next)) return false;
		if (mine) {
			const known = othersChangesKey.getState(state) as Others | undefined;
			others = (known?.apply(tr) ?? new Others()).with(receivedIn(mine.doc, next));
		}
	} catch {
		return false;
	}
	const before = {
		loaded: core.loaded,
		fileLists: core.fileLists,
		trackingAtOpen: core.trackingAtOpen,
		model: core.model,
	};
	const pictures = new Map(core.inserts.pendingMedia);
	/** The open document is still the one it was: so has to be what is behind it. */
	const restore = () => {
		Object.assign(core, before);
		core.inserts.pendingMedia.clear();
		for (const [name, picture] of pictures) core.inserts.pendingMedia.set(name, picture);
	};
	const kept = keepPictures(core, session, parts);
	const isStale =
		!!mine &&
		isHistoryStale(state, {
			before: core.model,
			after: session,
			parts: changedByOthers(kept.changed, mine.bytes, version.bytes),
		});

	const { trackChanges, trackFormatting } = session.model;
	core.loaded = session;
	core.fileLists = { ...session.model };
	core.trackingAtOpen = {
		...(trackChanges !== undefined && { trackChanges }),
		...(trackFormatting !== undefined && { trackFormatting }),
	};
	recordIncomingModel(tr, model);
	tr.setMeta('addToHistory', false)
		.setMeta(CONTROL_EDIT_META, true)
		.setMeta(trackChangesPluginKey, { tracked: true, replay: true })
		.setMeta(CARRIES_ANCHORS_META, staleTextblocks(next, BOOKMARK_ANCHORS))
		.setMeta(othersChangesKey, isStale ? new Others() : others);
	const settle = keepPlace(core);
	try {
		core.applyTransaction(tr, true, version.hasUnsaved ? 'dirty' : 'saved');
	} catch (error) {
		if (view.state !== state) throw error;
		restore();
		return false;
	}
	if (view.state === state) {
		restore();
		return false;
	}
	if (!tr.docChanged && !deepEqual(before.model, model)) core.pages.refreshPageStyles();
	settle(tr.mapping);
	if (isStale) view.updateState(withoutHistory(view.state));
	// What only the model holds (the document's properties, say) is the version's too.
	if (view.state.doc.eq(next)) core.model = model;
	if (kept.isRepaintNeeded) core.imageMedia.refresh();
	core.refreshControls();
	if (isStale) return 'restarted';
	const isInformation = (step: Step) =>
		step instanceof DocAttrStep && step.attr === 'documentInformation';
	const isUnchanged = tr.steps.every(isInformation) && isAlike(before.model, model);
	return isUnchanged && !kept.isRepaintNeeded ? 'unchanged' : 'steps';
}

/** Whether two models differ in the document properties at most. */
function isAlike(a: DocumentModel, b: DocumentModel): boolean {
	const [one, other] = [a, b].map((model) =>
		Object.fromEntries(Object.entries(model).filter(([name]) => !PROPERTIES.has(name))),
	);
	return deepEqual(one, other);
}

/** Values that are equal but not the same object, which `eq` tells apart in a document's attributes. */
function isSame(a: ReturnType<typeof modelToDoc>, b: ReturnType<typeof modelToDoc>): boolean {
	return (
		a.content.eq(b.content) &&
		Object.entries(b.attrs).every(([name, value]) => sameAttr(a.attrs[name], value))
	);
}

/**
 * `model` with the objects of `known` where they say the same, so that what was laid out and drawn
 * for them is still good. The blocks have the ids of the open document already.
 */
function withKnown(known: DocumentModel, model: DocumentModel): DocumentModel {
	const result = { ...model } as Record<string, unknown>;
	for (const [name, value] of Object.entries(known))
		if (name !== 'blocks' && value && typeof value === 'object' && deepEqual(value, result[name]))
			result[name] = value;
	const blocks = new Map<string, Block>(known.blocks.map((block) => [block.id, block]));
	result.blocks = model.blocks.map((block) => {
		const same = blocks.get(block.id);
		return same && deepEqual(same, block) ? same : block;
	});
	return result as unknown as DocumentModel;
}

/**
 * Pictures the version no longer has stay at hand while an undo can bring them back. In `changed`
 * are the names an undo must not use any more.
 */
function keepPictures(
	core: EditorCore,
	session: LoadedDocument,
	parts: ReadonlySet<string> | undefined,
): { changed: Set<string> | undefined; isRepaintNeeded: boolean } {
	const { pendingMedia } = core.inserts;
	const changed = parts && new Set(parts);
	let isRepaintNeeded = !parts;
	for (const [name, bytes] of core.loaded?.media ?? []) {
		if (!parts?.has(name)) continue;
		if (session.media?.has(name)) isRepaintNeeded = true;
		else {
			changed?.delete(name);
			if (!pendingMedia.has(name))
				pendingMedia.set(name, { bytes, contentType: imageContentType(name) });
		}
	}
	for (const [name, { bytes }] of pendingMedia) {
		const stored = session.media?.get(name);
		if (!stored) continue;
		if (!deepEqual(stored, bytes)) {
			changed?.add(name);
			isRepaintNeeded = true;
		}
		pendingMedia.delete(name);
	}
	return { changed, isRepaintNeeded };
}
