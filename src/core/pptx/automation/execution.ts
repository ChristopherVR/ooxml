import { PptxHandler } from '../core/PptxHandler';
import type { PptxData, PptxHandlerSaveOptions, PptxTheme } from '../index';

import type { ExecutionContext, ToolContext, ToolResult } from './types';

import { documentMimeType } from '../../embedding/storage';
import { sameBytes } from '../../opc/diff-packages';
import { preservedOfficeExtension } from '../../opc/vba-edit-apply';
import type { Doc as YDoc } from 'yjs';

// One clock per live document. Unlike a state vector, this also observes deletes.
// Neither the listener nor the clock retains the presentation or its snapshots.
const clocks = new WeakMap<YDoc, { revision: number }>();
const roomSnapshots = new WeakMap<Uint8Array, { doc: YDoc; revision: number; disk: Uint8Array }>();

function revisionOf(doc: YDoc): number {
	const existing = clocks.get(doc);
	if (existing) return existing.revision;
	const clock = { revision: 0 };
	doc.on('update', () => {
		clock.revision++;
	});
	clocks.set(doc, clock);
	return clock.revision;
}

const stale = () => new Error('The presentation changed while editing. Reload it and retry.');
/**
 * Load PptxData from a file, checking collaboration rooms first.
 * If a Y.Doc room is active the current in-memory state is dehydrated
 * so that unsaved edits are included in the tool's view of the document.
 */
export async function loadPresentation(
	filePath: string,
	execCtx: ExecutionContext,
): Promise<{ pptxData: PptxData; rawBytes: Uint8Array }> {
	const room = execCtx.collaboration?.getRoom(filePath);
	const doc = room?.ydoc;
	const revision = doc ? revisionOf(doc) : 0;
	const disk = new Uint8Array(await execCtx.filesystem.readFile(filePath));
	let rawBytes = disk;
	if (doc) {
		const codec = execCtx.collaboration?.getCodec(filePath);
		if (!codec) throw new Error('The open presentation has no collaboration codec.');
		rawBytes = new Uint8Array(await codec.dehydrate(doc));
		roomSnapshots.set(rawBytes, { doc, revision, disk });
	}
	const handler = new PptxHandler();
	const pptxData = await handler.load(arrayBufferOf(rawBytes));
	if (
		execCtx.collaboration?.getRoom(filePath)?.ydoc !== doc ||
		(doc && revisionOf(doc) !== revision)
	)
		throw stale();
	return { pptxData, rawBytes };
}

/**
 * The bytes as a standalone ArrayBuffer (a view into a pooled buffer must not leak the rest). The copy
 * goes through the Uint8Array constructor because `slice()` on a Node Buffer is a view, not a copy.
 */
export function arrayBufferOf(bytes: Uint8Array): ArrayBuffer {
	return new Uint8Array(bytes).buffer;
}

/**
 * Saves a deck a tool changed, loading the original first so package parts the model does not
 * hold (relationships, custom XML, media) are kept.
 */
export async function saveDeckBytes(
	result: Pick<ToolResult, 'pptxData' | 'saveOptions'>,
	original: Uint8Array,
): Promise<Uint8Array> {
	const handler = new PptxHandler();
	try {
		const loaded = await handler.load(arrayBufferOf(original));
		if (handler.requiresPresentationCopy() || handler.getVbaDescriptor()?.suspicious)
			throw new Error(
				'Save a separate copy to protect the original presentation’s macros or signatures.',
			);
		const deck = result.pptxData;
		await saveThemeEdits(handler, loaded.theme, deck.theme);
		return await handler.save(deck.slides, {
			headerFooter: deck.headerFooter,
			slideMasters: deck.slideMasters,
			...(deck.notesMaster &&
				differs(loaded.notesMaster, deck.notesMaster) && { notesMaster: deck.notesMaster }),
			...(deck.handoutMaster &&
				differs(loaded.handoutMaster, deck.handoutMaster) && { handoutMaster: deck.handoutMaster }),
			sections: deck.sections,
			presentationProperties: deck.presentationProperties,
			customShows: deck.customShows,
			// `pptxData.tableStyleMap` carries any in-memory table-style edits a tool made (e.g.
			// `set_table_style_section`, `create_table_style`); without forwarding it here those edits
			// were silently dropped on save even though the core save pipeline supports them.
			tableStyles: deck.tableStyleMap,
			...editedDocumentProperties(loaded, deck),
			...result.saveOptions,
		});
	} finally {
		handler.dispose();
	}
}

const differs = (a: unknown, b: unknown) => JSON.stringify(a) !== JSON.stringify(b);

/** Theme parts are only rewritten on request, so a tool's theme edit has to be applied to them. */
async function saveThemeEdits(
	handler: PptxHandler,
	loaded: PptxTheme | undefined,
	edited: PptxTheme | undefined,
): Promise<void> {
	if (edited?.colorScheme && differs(loaded?.colorScheme, edited.colorScheme))
		await handler.updateThemeColorScheme(edited.colorScheme);
	if (edited?.fontScheme && differs(loaded?.fontScheme, edited.fontScheme))
		await handler.updateThemeFontScheme(edited.fontScheme);
	if (edited?.name && edited.name !== loaded?.name) await handler.updateThemeName(edited.name);
}

/** The document property groups a tool changed; untouched groups stay as the file has them. */
function editedDocumentProperties(
	loaded: PptxData,
	edited: PptxData,
): Pick<PptxHandlerSaveOptions, 'coreProperties' | 'appProperties' | 'customProperties'> {
	return {
		...(edited.coreProperties &&
			differs(loaded.coreProperties, edited.coreProperties) && {
				coreProperties: edited.coreProperties,
			}),
		...(edited.appProperties &&
			differs(loaded.appProperties, edited.appProperties) && {
				appProperties: edited.appProperties,
			}),
		...(edited.customProperties &&
			differs(loaded.customProperties, edited.customProperties) && {
				customProperties: edited.customProperties,
			}),
	};
}

/**
 * Save mutated PptxData back: routes through collaboration Y.Doc or disk.
 */
export async function savePresentation(
	filePath: string,
	pptxData: PptxData,
	rawBytes: Uint8Array,
	execCtx: ExecutionContext,
	saveOptions?: ToolResult['saveOptions'],
): Promise<{ savedToDisk: boolean; routedThroughCollaboration: boolean }> {
	const snapshot = roomSnapshots.get(rawBytes);
	const doc = snapshot?.doc;
	const requireCurrentRoom = () => {
		if (
			execCtx.collaboration?.getRoom(filePath)?.ydoc !== doc ||
			(snapshot && revisionOf(snapshot.doc) !== snapshot.revision)
		)
			throw stale();
	};
	requireCurrentRoom();
	// A codec that omitted a VBA project or signatures must never be used as a save baseline.
	if (snapshot) await preservedOfficeExtension(snapshot.disk, rawBytes);
	const outputBytes = await saveDeckBytes({ pptxData, saveOptions }, rawBytes);
	const extension = await preservedOfficeExtension(rawBytes, outputBytes);
	if (!filePath.toLowerCase().endsWith('.' + extension))
		throw new Error(`The edited presentation requires a .${extension} file. Save a copy.`);

	if (doc) {
		const collaboration = execCtx.collaboration;
		const codec = collaboration?.getCodec(filePath);
		if (!codec || !collaboration) throw stale();
		const origin = collaboration.agentOrigin(execCtx.agentName ?? 'pptx-tool');
		requireCurrentRoom();
		await codec.hydrate(doc, outputBytes, origin);
	} else {
		if (!sameBytes(rawBytes, await execCtx.filesystem.readFile(filePath))) throw stale();
		requireCurrentRoom();
		await execCtx.filesystem.writeFile(filePath, outputBytes);
	}

	if (execCtx.collaboration?.getRoom(filePath)?.ydoc === doc)
		execCtx.viewer?.replaceContent(filePath, outputBytes, {
			markDirty: false,
			mimeType: documentMimeType(filePath),
		});
	return { savedToDisk: !doc, routedThroughCollaboration: !!doc };
}

/**
 * Execute a pure tool function with full collaboration-aware load/save pipeline.
 * Handles dehydrate-from-room → tool → hydrate-back-to-room routing automatically.
 */
export async function executeToolWithContext<T>(
	filePath: string,
	execCtx: ExecutionContext,
	toolFn: (ctx: ToolContext) => ToolResult<T> | Promise<ToolResult<T>>,
): Promise<
	T & { savedToDisk?: boolean | undefined; routedThroughCollaboration?: boolean | undefined }
> {
	const { pptxData, rawBytes } = await loadPresentation(filePath, execCtx);

	const toolResult = await toolFn({ pptxData });

	if (toolResult.dirty) {
		const saveResult = await savePresentation(
			filePath,
			toolResult.pptxData,
			rawBytes,
			execCtx,
			toolResult.saveOptions,
		);
		return { ...toolResult.result, ...saveResult };
	}

	return toolResult.result as T & {
		savedToDisk?: boolean | undefined;
		routedThroughCollaboration?: boolean | undefined;
	};
}
