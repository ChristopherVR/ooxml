/**
 * File > Options > User name is one name for every Office app on this device. In the suite it is
 * Settings > General > User name, else the person's name (`identity.js`), else what an app kept
 * from before. The person's name is only lent to the editors of this page: stored, the name of an
 * account would outlive its session and look like a typed one to the next tab.
 */
import { onPerson, personName } from './identity.js';
import { authorName, onSettings, settings, updateSettings } from './settings.js';

/** `store` is `{ provideOfficeUserName, officeUserNameChanged }` of `ooxml-ui/suite`. */
export function shareUserName(store) {
	const typed = settings().authorName;
	const stops = [
		store.provideOfficeUserName({
			name: () => authorName(personName()) ?? '',
			// Typed in an app's own Options: the suite's setting, unless it is the person's name.
			rename: (name) => updateSettings({ authorName: name === personName() ? '' : name }),
		}),
		onPerson(() => store.officeUserNameChanged()),
		onSettings(
			(next, keys) => keys.includes('authorName') && store.officeUserNameChanged(next.authorName),
		),
	];
	if (typed) store.officeUserNameChanged(typed);
	return () => stops.forEach((stop) => stop());
}
