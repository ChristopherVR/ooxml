/**
 * File > Options > User name is one name for every Office app on this device. The suite keeps it in
 * line with its own: Settings > General > User name, else the person's name (`identity.js`). A name
 * typed in an app's own Options becomes the suite's setting.
 */
import { onPerson, personName } from './identity.js';
import { authorName, onSettings, settings, updateSettings } from './settings.js';

const author = () => authorName(personName()) ?? '';

/** `store` is `{ onOfficeProfile, saveOfficeUserName }` of `ooxml-ui/suite`. */
export function shareUserName(store) {
	let current = author();
	// Nobody is known yet at the start: a name an app kept from an earlier visit stays.
	if (current) store.saveOfficeUserName(current);
	const update = () => {
		const next = author();
		if (next === current) return;
		current = next;
		store.saveOfficeUserName(next);
	};
	const stops = [
		onPerson(update),
		onSettings((_, keys) => keys.includes('authorName') && update()),
		store.onOfficeProfile(({ displayName }) => {
			// The shared profile holds a shorter name than the suite's.
			if (displayName === current.slice(0, 64).trim()) return;
			current = displayName;
			const own = displayName === personName() ? '' : displayName;
			if (own !== settings().authorName) updateSettings({ authorName: own });
			// Emptied while the profile or account has a name: that name applies again.
			if (author() !== displayName) store.saveOfficeUserName((current = author()));
		}),
	];
	return () => stops.forEach((stop) => stop());
}
