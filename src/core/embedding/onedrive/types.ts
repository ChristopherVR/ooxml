import type { CloudListing } from '../cloud-files';
import type { DocumentStorage } from '../storage';
import type {
	MergeChoices,
	MergeOverlap,
	StorageSaveOptions,
	StorageWatcher,
} from '../versioned-storage';

export type OneDriveKind = 'docx' | 'xlsx' | 'pptx' | 'vsdx';
/** Safe persisted identity. Never contains access tokens or temporary transfer URLs. */
export interface OneDriveFile {
	driveId: string;
	itemId: string;
	parentId?: string;
	name: string;
	kind: OneDriveKind;
	eTag: string;
	/** Changes only when the content changes (not the name or other metadata). */
	cTag?: string;
	webUrl?: string;
	access: 'read' | 'write' | 'unknown';
}
export interface OneDriveOpened {
	file: OneDriveFile;
	bytes: Uint8Array;
}
export interface OneDriveRequestOptions {
	signal?: AbortSignal;
}
export interface OneDriveSaveOptions extends OneDriveRequestOptions {
	/** Upload progress in bytes, reported once before the first fragment and after each one. */
	onProgress?: (sent: number, total: number) => void;
}
/** Identity of an item for browsing and opening without a sharing link. */
export interface OneDriveItemRef {
	driveId: string;
	itemId: string;
}
export interface OneDriveOpenOptions extends OneDriveRequestOptions {
	/** Download progress in bytes (`total` when Content-Length is known). */
	onProgress?: (loaded: number, total?: number) => void;
}
export interface OneDriveListOptions extends OneDriveRequestOptions {
	/** The `next` of the previous page: a validated Graph paging link. */
	page?: string;
	/** Page size, 1 to 200. Default 100. */
	top?: number;
}
export interface OneDriveShareOptions {
	type: 'view' | 'edit';
	scope: 'anonymous' | 'organization' | 'users';
}
export interface OneDriveClient {
	open(shareUrl: string, options?: OneDriveOpenOptions): Promise<OneDriveOpened>;
	read(file: OneDriveFile, options?: OneDriveOpenOptions): Promise<OneDriveOpened>;
	/** Open by identity (from a listing) with one metadata request and one download. */
	openItem(item: OneDriveItemRef, options?: OneDriveOpenOptions): Promise<OneDriveOpened>;
	/** Current identity and ETag of a file without downloading its content. */
	metadata(file: OneDriveFile, options?: OneDriveRequestOptions): Promise<OneDriveFile>;
	/** Children of a folder; the drive root when `folder` is omitted. */
	list(folder?: OneDriveItemRef, options?: OneDriveListOptions): Promise<CloudListing>;
	recent(options?: OneDriveListOptions): Promise<CloudListing>;
	search(query: string, options?: OneDriveListOptions): Promise<CloudListing>;
	save(file: OneDriveFile, bytes: Uint8Array, options?: OneDriveSaveOptions): Promise<OneDriveFile>;
	saveCopy(
		file: OneDriveFile,
		bytes: Uint8Array,
		name?: string,
		options?: OneDriveRequestOptions,
	): Promise<OneDriveOpened>;
	share(
		file: OneDriveFile,
		link: OneDriveShareOptions,
		options?: OneDriveRequestOptions,
	): Promise<string>;
	/**
	 * Follows the drive of a file for live changes: Microsoft Graph's socket.io notifications where
	 * they work, otherwise `check` at an interval. Returns how to stop. A client without it (your
	 * own, or a test's) has no live changes.
	 */
	watch?(file: OneDriveItemRef, watcher: StorageWatcher, options?: OneDriveLiveOptions): () => void;
}
/** How a OneDrive file is followed while it is open. */
export interface OneDriveLiveOptions {
	/**
	 * Connect to the notification service that Microsoft Graph names for the drive (a WebSocket to a
	 * Microsoft host). Default true. `false`: only ask Graph for the file's revision regularly.
	 */
	notifications?: boolean;
	/** Between two questions without notifications, in milliseconds. Default 15000, minimum 5000. */
	pollMs?: number;
	/** The WebSocket to use where the platform has none or a host wraps it. */
	WebSocket?: new (url: string) => OneDriveSocket;
}
/** The part of `WebSocket` the notifications use. */
export interface OneDriveSocket {
	send(data: string): void;
	close(): void;
	onclose: ((event: never) => void) | null;
	onerror: ((event: never) => void) | null;
	onmessage: ((event: { data: unknown }) => void) | null;
}
export interface OneDriveClientOptions {
	getAccessToken: () => Promise<string>;
	fetch?: typeof globalThis.fetch;
	maxBytes?: number;
	timeoutMs?: number;
	/**
	 * Bytes per upload request: a multiple of 320 KiB below 60 MiB. Default is the largest allowed
	 * (59.6875 MiB), so a file up to that size uploads in one request; each extra request costs
	 * OneDrive seconds of server time. Smaller fragments only help a host that resumes uploads.
	 */
	uploadFragmentBytes?: number;
	/** Trusted host policy; token scopes or a sharing link alone do not establish edit access. */
	canWrite?: (file: Readonly<OneDriveFile>) => boolean | Promise<boolean>;
}
export type OneDriveErrorCode =
	| 'invalid-link'
	| 'authentication'
	| 'access-denied'
	| 'conflict'
	| 'locked'
	| 'unsupported'
	| 'too-large'
	| 'invalid-response'
	| 'network';
export class OneDriveError extends Error {
	constructor(
		public readonly code: OneDriveErrorCode,
		message: string,
		public readonly status?: number,
		/** How long the service asked to be left alone (`Retry-After`), in milliseconds. */
		public readonly retryAfterMs?: number,
	) {
		super(message);
		this.name = 'OneDriveError';
	}
}
export interface OneDriveConflict {
	base: OneDriveOpened;
	local: Uint8Array;
	remote: OneDriveOpened;
	/** Unresolved merge diagnostics. These never contain a caught provider exception. */
	issues?: readonly string[];
	/**
	 * Every place that needs a decision, when a version can be chosen for each of them: save again
	 * with `choices`. Absent when only a whole file can be chosen.
	 */
	overlaps?: readonly MergeOverlap[];
}
export class OneDriveConflictError extends OneDriveError {
	constructor(public readonly conflict: OneDriveConflict) {
		super(
			'conflict',
			'The changes could not be combined automatically. Your edits are retained for resolution.',
		);
		this.name = 'OneDriveConflictError';
	}
}
export interface OneDriveMergeInput extends OneDriveConflict {
	kind: OneDriveKind;
	/** The versions chosen for overlaps: pass them on to the format's merger. */
	choices?: MergeChoices;
	signal?: AbortSignal;
}
export type OneDriveMergeResult =
	| { status: 'merged'; bytes: Uint8Array }
	| {
			status: 'unresolved';
			issues: readonly string[];
			overlaps?: readonly MergeOverlap[];
	  };
export interface OneDriveSessionOptions {
	/**
	 * A format-aware three-way merger. Without one, the editor that saves through `storage` may bring
	 * its own; `false` never merges. No generic ZIP or last-writer fallback is provided.
	 */
	merge?:
		| ((input: OneDriveMergeInput) => OneDriveMergeResult | Promise<OneDriveMergeResult>)
		| false;
	/** Maximum fresh-remote rebases per save when merge is supplied. Default 3, maximum 10. */
	maxMergeAttempts?: number;
	/**
	 * Live changes: while the file is open, the editor shows what others store and saves its own
	 * edits by itself. Default false. It sends requests of its own (see `PRIVACY.md`).
	 */
	live?: boolean | OneDriveLiveOptions;
}
export interface OneDriveSessionSnapshot {
	file: OneDriveFile;
	baseBytes: Uint8Array;
	conflict: OneDriveConflict | null;
}
export interface OneDriveSession {
	getSnapshot(): OneDriveSessionSnapshot;
	save(bytes: Uint8Array, options?: StorageSaveOptions): Promise<OneDriveFile>;
	reload(options?: OneDriveRequestOptions): Promise<OneDriveOpened>;
	saveCopy(
		bytes?: Uint8Array,
		name?: string,
		options?: OneDriveRequestOptions,
	): Promise<OneDriveOpened>;
	storage: DocumentStorage;
	/** Resolves once everything asked for so far is done, a version just `shown` included. */
	idle(): Promise<void>;
}
