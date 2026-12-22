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

/** A document started with File > New: it belongs to no file until the user saves it as one. */
export interface CreatedDocument {
	/** Its own recovery and version-history key, never the replaced document's. */
	readonly key: string;
	/** The replaced document was kept for recovery under a key, so this one is too. */
	readonly keyed: boolean;
	/** The host's name and path when it was created: different ones mean the host has named it. */
	readonly hostFileName: string | undefined;
	readonly hostFilePath: string | undefined;
}

export interface CloudDocumentController extends PptxController<CloudDocumentState> {
	/** A cloud file was opened and loaded: its storage and edit right now apply. */
	open(file: CloudOpenedFile): void;
	/**
	 * File > New replaced the document: the cloud file, and the host's file name and path, belong
	 * to the old one and no longer apply. Pass the host's own values.
	 */
	startNew(host: Pick<CloudDocumentHostValues, 'fileName' | 'filePath'>): void;
	/** Another document was loaded (device, recent or a host content change). */
	clear(): void;
}

let createdDocuments = 0;

/** Unique across sessions; its last part is the name a recovery list shows. */
function createdDocumentKey(): string {
	return `new:${Date.now().toString(36)}-${++createdDocuments}/presentation.pptx`;
}

export function createCloudDocumentController(): CloudDocumentController {
	const store = createControllerStore<CloudDocumentState>({ file: null });
	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		open: (file) => store.set({ file }),
		startNew: (host) => {
			const { file, created } = store.getSnapshot();
			store.set({
				file: null,
				created: {
					key: createdDocumentKey(),
					keyed: Boolean(file || created?.keyed || host.filePath),
					hostFileName: host.fileName,
					hostFilePath: host.filePath,
				},
			});
		},
		clear: () => {
			const { file, created } = store.getSnapshot();
			if (file || created) {
				store.set({ file: null });
			}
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
}

/**
 * Whether Save has a place to write the open document to. File > New then starts a clean document
 * instead of an undoable swap: after Undo, the old slides would no longer know their file.
 */
export function hasNamedSaveTarget(view: CloudDocumentView): boolean {
	return !view.newDocument && Boolean(view.storage || view.fileName || view.filePath);
}

const newDocumentStorages = new WeakMap<DocumentStorage, DocumentStorage>();

/** `storage` for a document without a file: every save is a Save As, so no old file is written. */
function newDocumentStorage(storage: DocumentStorage): DocumentStorage {
	let wrapper = newDocumentStorages.get(storage);
	if (!wrapper) {
		wrapper = Object.create(storage, {
			save: {
				value: (bytes: Uint8Array, meta: DocumentSaveMeta) =>
					storage.save(bytes, { ...meta, reason: 'saveAs' }),
				enumerable: true,
			},
		}) as DocumentStorage;
		newDocumentStorages.set(storage, wrapper);
	}
	return wrapper;
}

/**
 * What the viewer uses for storage, edit right, name and recovery key: the host's own, or the
 * open cloud file's. The stricter edit right wins, so a read-only host stays read-only.
 *
 * A document started with File > New (`created`) keeps the host's storage and edit right only: it
 * has no name, its saves reach the storage as `saveAs`, and its recovery copy has its own key.
 * That ends when another document loads or the host passes another name or path.
 */
export function resolveCloudDocumentView(
	file: CloudOpenedFile | null,
	host: CloudDocumentHostValues,
	created?: CreatedDocument,
): CloudDocumentView {
	if (
		!file &&
		created &&
		created.hostFileName === host.fileName &&
		created.hostFilePath === host.filePath
	) {
		return {
			storage: host.storage && newDocumentStorage(host.storage),
			canEdit: host.canEdit,
			fileName: undefined,
			filePath: created.keyed ? created.key : undefined,
			newDocument: created.key,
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
