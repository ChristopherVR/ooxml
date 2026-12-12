import { secureRandomToken } from './secure-random';

const TAB_ID_KEY = 'pptx-viewer-session-tab';

/**
 * This tab's session id, or `null` when `sessionStorage` is unavailable (a
 * sandboxed iframe, or a browser with storage disabled).
 *
 * @param create Mint and persist an id when the tab does not have one yet.
 *   Reads pass `false` so a fresh tab never claims another tab's record.
 */
export function getSessionTabId(create = false): string | null {
	try {
		if (typeof sessionStorage === 'undefined') {
			return null;
		}
		const existing = sessionStorage.getItem(TAB_ID_KEY);
		if (existing) {
			return existing;
		}
		if (!create) {
			return null;
		}
		const id = secureRandomToken(12);
		sessionStorage.setItem(TAB_ID_KEY, id);
		return id;
	} catch {
		return null;
	}
}
