import { boundDocuments } from './form-owners';
import type { VbaControlEventName, VbaLoadRequest } from './protocol';
import { VBA_NAME } from './wire';

/**
 * The control events a document module may handle. All are raised without arguments: an event whose
 * handler takes some (`DblClick`, `KeyDown`) is not offered.
 */
export const VBA_CONTROL_EVENTS: readonly VbaControlEventName[] = [
	'Click',
	'Change',
	'GotFocus',
	'LostFocus',
	'SpinUp',
	'SpinDown',
	'Scroll',
	'DropButtonClick',
];

export const MAX_CONTROLS = 256;
const MAX_CONTROL_NAME = 40;

/**
 * The controls of each document module, by the module's name and then by lower-case control name.
 * Both ends derive them from the request they share. The names come from a file, so one that cannot
 * be told apart is left without events and never stops the project: a repeated name, one a member
 * of the document already has (`Range`), and one its own events begin with (`Worksheet_Change`).
 */
export function controlOwners(
	request: Pick<VbaLoadRequest, 'modules' | 'classes' | 'documentObjects'>,
): ReadonlyMap<string, ReadonlyMap<string, string>> {
	const owners = new Map<string, ReadonlyMap<string, string>>();
	for (const [module, { object, controls }] of boundDocuments(request)) {
		if (!controls?.length || !object.class || object.class === 'UserForm') continue;
		const cls = request.classes.find((each) => each.name === object.class);
		const taken = new Set([object.class.toLowerCase()]);
		for (const member of cls?.members ?? []) taken.add(member.name.toLowerCase());
		const names = new Map<string, string>();
		for (const name of controls.slice(0, MAX_CONTROLS)) {
			const key = name.toLowerCase();
			if (!VBA_NAME.test(name) || name.length > MAX_CONTROL_NAME) continue;
			if (taken.has(key)) names.delete(key);
			else names.set(key, name);
			taken.add(key);
		}
		if (names.size) owners.set(module, names);
	}
	return owners;
}
