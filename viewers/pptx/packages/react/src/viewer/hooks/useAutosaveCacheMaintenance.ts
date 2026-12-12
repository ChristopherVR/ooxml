import type { DocumentStorage, ViewerOptions } from 'ooxml-ui/pptx';
import {
	clearAutosaveSnapshots,
	clearClosedAutosaveSnapshot,
	pruneExpiredAutosaveSnapshots,
	shouldClearAutosaveCacheOnClose,
} from 'ooxml-ui/pptx';
import { useCallback, useEffect, useRef } from 'react';

// Keep this callback outside the viewer's render scope: browser listeners must
// not retain a render's full slide state through a shared lexical context.
function clearOptionsCache(storage: DocumentStorage | undefined): void {
	void clearAutosaveSnapshots(storage).catch(() => {
		// Browser lifecycle cleanup cannot report a storage failure.
	});
}

/**
 * Full-viewer cache maintenance, separate from the headless options store. With a host
 * recovery store (`storage`), the sweeps run against it only when it lists its copies;
 * otherwise retention is the host's job (see the shared `autosave-maintenance`).
 */
export function useAutosaveCacheMaintenance(
	viewerOptions: ViewerOptions,
	storage?: DocumentStorage,
	filePath?: string,
): () => void {
	const storageRef = useRef(storage);
	storageRef.current = storage;
	const closing = useRef({ viewerOptions, filePath });
	closing.current = { viewerOptions, filePath };
	// File > Options > Save > "cache retention": a one-time sweep per mount is
	// enough, since a fresh snapshot only ever lands with a fresh timestamp.
	useEffect(() => {
		void pruneExpiredAutosaveSnapshots(viewerOptions, storageRef.current).catch(() => {
			// Best-effort background maintenance; a blocked store skips it.
		});
		// eslint-disable-next-line react-hooks/exhaustive-deps -- one sweep per mount, not per option edit
	}, []);

	// An options change or a cancelled navigation must never count as closing a deck.
	useEffect(() => {
		const clearIfRequested = (event?: PageTransitionEvent): void => {
			if (!event?.persisted && shouldClearAutosaveCacheOnClose(closing.current.viewerOptions)) {
				clearClosedAutosaveSnapshot(closing.current.filePath, storageRef.current);
			}
		};
		window.addEventListener('pagehide', clearIfRequested);
		return () => {
			window.removeEventListener('pagehide', clearIfRequested);
			clearIfRequested();
		};
	}, []);

	const clearHostCache = useCallback(() => clearOptionsCache(storageRef.current), []);
	// Without a host store the callback is one module-level function, stable across mounts.
	return storage ? clearHostCache : clearBrowserCache;
}

const clearBrowserCache = (): void => clearOptionsCache(undefined);
