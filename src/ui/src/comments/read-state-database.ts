import type { CommentReadStateProvider } from 'ooxml-core/embedding';

/** Where a standalone editor keeps which comments were read. The suite uses one per profile. */
export const COMMENT_READ_DATABASE = 'ooxml-comment-read';

/** Deletes that database, without loading the code that reads it. A no-op when there is none. */
function deleteCommentReadDatabase(): Promise<void> {
	return new Promise<void>((resolve) => {
		const request = indexedDB.deleteDatabase(COMMENT_READ_DATABASE);
		// Open connections close themselves for it (`storage/idb-connection.ts`), then it proceeds.
		request.onsuccess = request.onerror = () => resolve();
	}).catch(() => {});
}

/** Forgets which comments were read, in the host's store when it has one. */
export async function clearCommentReadState(
	provider: CommentReadStateProvider | undefined,
): Promise<void> {
	await (provider ? provider.clear?.() : deleteCommentReadDatabase());
}
