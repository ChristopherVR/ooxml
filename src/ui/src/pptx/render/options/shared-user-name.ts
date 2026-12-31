/**
 * General > User name is the name of the person, not of PowerPoint: Word, Excel and Visio keep it
 * in the profile every Office app on this device shares, so PowerPoint reads and writes it there.
 */
import {
	officeUserName,
	onOfficeProfile,
	saveOfficeUserName,
} from '../../../chrome/account-profile';
import type { ViewerOptionsStore } from './viewer-options-store';

export { saveOfficeUserName };

/**
 * Gives `store` the shared name, now and after each change, for as long as the store is in use.
 * `saved` is the name PowerPoint kept by itself before the name was shared.
 */
export function followSharedUserName(store: ViewerOptionsStore, saved = ''): void {
	const name = officeUserName();
	if (name) store.setValue('general', 'userName', name);
	else if (saved) saveOfficeUserName(saved);
	// A store has no end of its own, so the page must not be what keeps it alive.
	const used = new WeakRef(store);
	const stop = onOfficeProfile(({ displayName }) => {
		const current = used.deref();
		if (!current) stop();
		else if (current.getValue('general', 'userName') !== displayName)
			current.setValue('general', 'userName', displayName);
	});
}
