/**
 * File > Open > cloud places (OneDrive, or a host's own provider), shared by all five bindings.
 *
 * A host passes `fileProviders`; the Open page then renders `<pptx-ui-open-places>` (the shared
 * `<office-ui-open-places>`), which lists "This device" plus one place per provider. A file opened there is loaded
 * through the viewer's normal open path, and this controller remembers it so File > Save, Save As
 * and recovery of THIS document go to `file.storage` (and a file the service leaves read-only
 * stays read-only) until another document is loaded. The bindings only render the places and map
 * {@link resolveCloudDocumentView} onto their own storage, edit and name props.
 *
 * @module render/cloud-open
 */
import type { CloudOpenedFile, DocumentSaveMeta, DocumentStorage } from 'ooxml-core/embedding';

import { DEFAULT_CLOUD_FILES_LABELS } from '../../files/cloud-files-labels';
import type { OfficeCloudFilesLabels } from '../../files/cloud-files-labels';
import type { OfficeOpenPlacesLabels } from '../../files/open-places';
import { DEFAULT_CONNECTED_SERVICES_LABELS } from '../../files/connected-services';
import type { OfficeConnectedServicesLabels } from '../../files/connected-services';
import { createControllerStore } from './controller/controller';
import type { PptxController } from './controller/controller';

export type { CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
export type { OfficeOpenPlacesLabels } from '../../files/open-places';
export type { OfficeConnectedServicesLabels } from '../../files/connected-services';

/** The kinds a PowerPoint File > Open cloud place offers. */
export const CLOUD_OPEN_ACCEPT = ['pptx'] as const;

/** Matches every binding's translate function (see `BackstageTranslate`). */
type Translate = (key: string, params?: Record<string, string | number>) => string;

/** The element's labels from the viewer dictionary (`pptx.cloudFiles.<label>`), English fallback. */
export function cloudFilesLabels(translate: Translate): OfficeCloudFilesLabels {
	const labels = { ...DEFAULT_CLOUD_FILES_LABELS };
	for (const name of Object.keys(labels) as (keyof OfficeCloudFilesLabels)[]) {
		const key = `pptx.cloudFiles.${name}`;
		// The element fills `{provider}`, `{name}` and `{percent}` itself, so hand them back as is.
		const text = translate(key, {
			provider: '{provider}',
			name: '{name}',
			percent: '{percent}',
		});
		if (text && text !== key) {
			labels[name] = text;
		}
	}
	return labels;
}

/** The labels of `<pptx-ui-open-places>`: the place tabs plus the cloud browser's own. */
export function openPlacesLabels(translate: Translate): OfficeOpenPlacesLabels {
	return {
		...cloudFilesLabels(translate),
		thisDevice: translate('pptx.backstage.thisDevice'),
		places: translate('pptx.backstage.places'),
	};
}

/**
 * The labels of File > Account's `<pptx-ui-connected-services>` from the viewer dictionary
 * (`pptx.cloudFiles.connected<Label>`), English fallback. `{provider}` is filled by the element.
 */
export function connectedServicesLabels(translate: Translate): OfficeConnectedServicesLabels {
	const labels = { ...DEFAULT_CONNECTED_SERVICES_LABELS };
	for (const name of Object.keys(labels) as (keyof OfficeConnectedServicesLabels)[]) {
		const key = `pptx.cloudFiles.connected${name.charAt(0).toUpperCase()}${name.slice(1)}`;
		const text = translate(key, { provider: '{provider}' });
		if (text && text !== key) {
			labels[name] = text;
		}
	}
	return labels;
}

export interface CloudDocumentState {
	/** The cloud file now open, or null when the open document did not come from a cloud place. */
	readonly file: CloudOpenedFile | null;
	/** Set while the open document was started with File > New and has no file of its own yet. */
	readonly created?: CreatedDocument;
}

/**
 * A document started with File > New: it belongs to no file until a Save As gave it one
 * ({@link CreatedDocument.savedName}). It ends only when another document takes its place, or when
 * the host follows with the name it was saved under. A host that renames the replaced file, or
 * whose path for it arrives late, does not end it.
 */
export interface CreatedDocument {
	/** Its own recovery and version-history key, never the replaced document's. */
	readonly key: string;
	/** The replaced document was kept for recovery under a key, so this one is too. */
	readonly keyed: boolean;
	/** The host's name and path when it was created, to tell when the host follows. */
	readonly hostFileName: string | undefined;
	readonly hostFilePath: string | undefined;
	/** The name it was saved under: later saves go there. */
	readonly savedName?: string;
	/** The host took the document as a file of its own, under this name. */
	readonly saved: (fileName: string) => void;
}

export interface CloudDocumentController extends PptxController<CloudDocumentState> {
	/** A cloud file was opened and loaded: its storage and edit right now apply. */
	open(file: CloudOpenedFile): void;
	/**
	 * File > New replaced the document: the cloud file, and the host's file name and path, belong
	 * to the old one and no longer apply. Pass the host's own values.
	 */
	startNew(host: Pick<CloudDocumentHostValues, 'fileName' | 'filePath'>): void;
	/**
	 * A save went to `fileName`. Under another name that is another file: the open document is that
	 * one from now on, with a recovery copy of its own. A document without a cloud file only stops
	 * being {@link isPicked}.
	 */
	savedAs(fileName: string): void;
	/** Another document was loaded (device or recent). */
	clear(): void;
	/**
	 * The user picked the open document from this device or from Recent, and no save has put it in
	 * the host's storage since: what that holds is another document.
	 */
	isPicked(): boolean;
	/**
	 * The host passed content. That is another document, unless the host only hands back what the
	 * viewer gave it: `onContentChange={setContent}` must not turn a new presentation, or a cloud
	 * file, into the host's own file. Tells whether the open document stays.
	 */
	hostContent(content: ArrayBuffer | Uint8Array | null | undefined): boolean;
	/** The same value for as long as the same document is open. */
	identity(): object;
	/** Remembers what `serialize` gives as bytes of the document that is open now. */
	track<T extends Uint8Array | null>(serialize: () => Promise<T>): Promise<T>;
}

/** The latest bytes a document was serialised to; a host may hand any of them back. */
const REMEMBERED_OUTPUTS = 16;

/** FNV-1a: only told apart from outputs of the same length of the same document. */
function contentHash(bytes: Uint8Array): number {
	let hash = 0x811c9dc5;
	for (let index = 0; index < bytes.length; index += 1) {
		hash = Math.imul(hash ^ bytes[index]!, 0x01000193);
	}
	return hash >>> 0;
}

/** Recognises a document's own bytes, or a copy of them, without keeping them alive. */
function createOutputMemory() {
	const buffers = new WeakSet<ArrayBufferLike>();
	const copies: { length: number; hash: number }[] = [];
	return {
		remember(bytes: Uint8Array): void {
			buffers.add(bytes.buffer);
			copies.push({ length: bytes.length, hash: contentHash(bytes) });
			if (copies.length > REMEMBERED_OUTPUTS) copies.shift();
		},
		has(content: ArrayBuffer | Uint8Array): boolean {
			const bytes = content instanceof Uint8Array ? content : new Uint8Array(content);
			if (buffers.has(bytes.buffer)) return true;
			const sameLength = copies.filter(({ length }) => length === bytes.length);
			if (sameLength.length === 0) return false;
			const hash = contentHash(bytes);
			return sameLength.some((copy) => copy.hash === hash);
		},
	};
}

/** What a document without a name is saved as. */
const NEW_DOCUMENT_NAME = 'presentation.pptx';

let createdDocuments = 0;

/** Unique across sessions; its last part is the name a recovery list shows. */
function createdDocumentKey(): string {
	return `new:${Date.now().toString(36)}-${++createdDocuments}/${NEW_DOCUMENT_NAME}`;
}

/** The document started with File > New, while it has no file of its own. */
export function documentWithoutFile({
	file,
	created,
}: CloudDocumentState): CreatedDocument | undefined {
	return !file && created?.savedName === undefined ? created : undefined;
}

/** The host stored `created` itself and told so: it is a file from now on, like after a save. */
export function acknowledgeNewDocument(created: CreatedDocument): void {
	created.saved(NEW_DOCUMENT_NAME);
}

export function createCloudDocumentController(): CloudDocumentController {
	const store = createControllerStore<CloudDocumentState>({ file: null });
	// Of the open document; the host's own needs none, its content always replaces it.
	let outputs: ReturnType<typeof createOutputMemory> | undefined;
	let isPicked = false;
	let identity = {};
	const close = (picked: boolean): void => {
		const { file, created } = store.getSnapshot();
		isPicked = picked;
		identity = {};
		outputs = picked ? createOutputMemory() : undefined;
		if (file || created) {
			store.set({ file: null });
		}
	};
	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		open: (file) => {
			isPicked = false;
			identity = {};
			outputs = createOutputMemory();
			store.set({ file });
		},
		startNew: (host) => {
			const { file, created } = store.getSnapshot();
			const key = createdDocumentKey();
			isPicked = false;
			identity = {};
			outputs = createOutputMemory();
			store.set({
				file: null,
				created: {
					key,
					keyed: Boolean(file || created?.keyed || host.filePath),
					hostFileName: host.fileName,
					hostFilePath: host.filePath,
					saved: (savedName) => {
						const current = store.getSnapshot().created;
						// A slow save may land after the next New or Open.
						if (current?.key === key && current.savedName !== savedName) {
							store.set({ file: null, created: { ...current, savedName } });
						}
					},
				},
			});
		},
		savedAs: (fileName) => {
			isPicked = false;
			const { file } = store.getSnapshot();
			if (file && file.fileName !== fileName) {
				const entry = { ...file.entry, id: `${file.entry.id}/${fileName}`, name: fileName };
				store.set({ file: { ...file, entry, fileName } });
			}
		},
		clear: () => close(true),
		isPicked: () => isPicked,
		identity: () => identity,
		hostContent: (content) => {
			if (content && outputs?.has(content)) return true;
			close(false);
			return false;
		},
		track: async (serialize) => {
			// Read first: the bytes belong to the document that was open when this started.
			const memory = outputs;
			const bytes = await serialize();
			if (bytes) memory?.remember(bytes);
			return bytes;
		},
	};
}

export interface CloudDocumentHostValues {
	storage: DocumentStorage | undefined;
	canEdit: boolean;
	fileName: string | undefined;
	filePath: string | undefined;
}

export interface CloudDocumentView extends CloudDocumentHostValues {
	/** The recovery key of a document started with File > New, while it has no file of its own. */
	readonly newDocument?: string;
	/** Its key as long as it is open, also once it was saved, so its recovery copy stays findable. */
	readonly documentKey?: string;
}

/**
 * Whether Save has a place to write the open document to. File > New then starts a clean document
 * instead of an undoable swap: after Undo, the old slides would no longer know their file.
 */
export function hasNamedSaveTarget(view: CloudDocumentView): boolean {
	return !view.newDocument && Boolean(view.storage || view.fileName || view.filePath);
}

type NewDocumentStorages = WeakMap<DocumentStorage, DocumentStorage>;

/** By document (its first state) and storage, so a re-render gets the same one: unsaved, saved. */
const newDocumentStorages = new WeakMap<
	CreatedDocument['saved'],
	readonly [NewDocumentStorages, NewDocumentStorages]
>();

const OTHER_STORAGE_METHODS = [
	'open',
	'reload',
	'readRecovery',
	'writeRecovery',
	'clearRecovery',
	'replaceRecovery',
	'listRecovery',
] as const satisfies readonly (keyof DocumentStorage)[];

/**
 * `storage` for a document started with File > New. Until it has a file every save is a Save As,
 * so no old file is written. A save that succeeds, and that neither side calls a separate copy,
 * makes the document the file it was saved as, named by the storage if it reports a name.
 */
function newDocumentStorage(storage: DocumentStorage, created: CreatedDocument): DocumentStorage {
	let byState = newDocumentStorages.get(created.saved);
	if (!byState) {
		byState = [new WeakMap(), new WeakMap()];
		newDocumentStorages.set(created.saved, byState);
	}
	const isNew = created.savedName === undefined;
	const wrappers = byState[isNew ? 0 : 1];
	let wrapper = wrappers.get(storage);
	if (!wrapper) {
		const properties: PropertyDescriptorMap = {
			save: {
				value: async (bytes: Uint8Array, meta: DocumentSaveMeta) => {
					const result = await storage.save(bytes, isNew ? { ...meta, reason: 'saveAs' } : meta);
					if (!result?.keepOriginal && !meta.keepOriginal) {
						created.saved(result?.fileName?.trim() || meta.fileName);
					}
					return result;
				},
				enumerable: true,
			},
		};
		// Called on the storage itself: a class with private fields accepts no other `this`.
		for (const name of OTHER_STORAGE_METHODS) {
			const method: unknown = storage[name];
			if (typeof method === 'function') {
				properties[name] = { value: method.bind(storage), enumerable: true };
			}
		}
		wrapper = Object.create(storage, properties) as DocumentStorage;
		wrappers.set(storage, wrapper);
	}
	return wrapper;
}

/** Documents whose host now passes the name they were saved under: its values apply from then on. */
const followedDocuments = new WeakSet<CreatedDocument['saved']>();

function hostFollows(created: CreatedDocument, host: CloudDocumentHostValues): boolean {
	if (
		created.savedName !== undefined &&
		created.savedName === host.fileName &&
		(created.hostFileName !== host.fileName || created.hostFilePath !== host.filePath)
	) {
		followedDocuments.add(created.saved);
	}
	return followedDocuments.has(created.saved);
}

/**
 * What the viewer uses for storage, edit right, name and recovery key: the host's own, or the
 * open cloud file's. The stricter edit right wins, so a read-only host stays read-only.
 *
 * A document started with File > New (`created`) keeps the host's storage and edit right only: it
 * has no name, its saves reach the storage as `saveAs`, and its recovery copy has its own key.
 * Once such a save succeeded, it is the file it was saved as: it has that name, and saves are plain
 * again. A later Save As that gives it another name renames it.
 */
export function resolveCloudDocumentView(
	file: CloudOpenedFile | null,
	host: CloudDocumentHostValues,
	created?: CreatedDocument,
): CloudDocumentView {
	if (!file && created && !hostFollows(created, host)) {
		const { key, savedName } = created;
		const isNew = savedName === undefined;
		return {
			storage: host.storage && newDocumentStorage(host.storage, created),
			canEdit: host.canEdit,
			fileName: savedName,
			filePath: created.keyed ? key : undefined,
			documentKey: key,
			...(isNew && { newDocument: key }),
		};
	}
	if (!file) {
		return host;
	}
	return {
		storage: file.storage,
		canEdit: host.canEdit && file.canEdit,
		fileName: file.fileName,
		filePath: `cloud:${file.entry.id}`,
	};
}
