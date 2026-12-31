/**
 * General > User name is the name of the person, not of PowerPoint: Word, Excel and Visio keep it
 * in the profile every Office app on this device shares, so PowerPoint reads and writes it there.
 */
import {
	officeUserName,
	onOfficeProfile,
	saveOfficeUserName,
} from '../../../chrome/account-profile';
import type { StoredViewerOptions } from './viewer-options';
import type { ViewerOptionsStore } from './viewer-options-store';

export { officeUserName, saveOfficeUserName };

/** What PowerPoint keeps for itself: everything but the name, or a cleared one would come back. */
export function withoutUserName(options: StoredViewerOptions): StoredViewerOptions {
	if (options.general?.userName === undefined) return options;
	const { userName: _, ...general } = options.general;
	const { general: __, ...rest } = options;
	return Object.keys(general).length ? { ...rest, general } : rest;
}

/** Gives `store` the shared name, now and after each change, for as long as the store is in use. */
export function followSharedUserName(store: ViewerOptionsStore): void {
	const name = officeUserName();
	if (name) store.setValue('general', 'userName', name);
	// A store has no end of its own, so the page must not be what keeps it alive.
	const used = new WeakRef(store);
	const stop = onOfficeProfile(({ displayName }) => {
		const current = used.deref();
		if (!current) stop();
		else if (current.getValue('general', 'userName') !== displayName)
			current.setValue('general', 'userName', displayName);
	});
}
