import { VbaHostError } from './host-objects';
import { officeIndex, officeLong } from './office';
import type { VbaWireObject, VbaWireValue } from './wire';

/** Only explicitly declared members of document objects can be called. */
export const unoRead = (name: string, ...params: string[]) => ({
	name,
	get: true,
	params,
	required: params.length,
});
export const unoCall = (name: string, ...params: string[]) => ({
	name,
	call: true,
	params,
	required: params.length,
});
export const unoProperty = (name: string) => [
	{ name, get: true, let: true, params: [] },
	unoRead('get' + name),
	unoCall('set' + name, 'NewValue'),
];

export function unoString(value?: VbaWireValue): string {
	if (value?.t !== 'string') throw new VbaHostError(13);
	return value.v;
}

export const unoIndexMembers = [
	unoRead('Count'),
	unoRead('getCount'),
	unoRead('hasElements'),
	unoRead('getByIndex', 'Index'),
];

/** UNO XIndexAccess is zero based. Do not allocate a handle for every item. */
export function unoIndexAccess<T>(items: () => readonly T[], wrap: (item: T) => VbaWireObject) {
	const count = () => officeLong(items().length);
	return {
		Count: count,
		getCount: count,
		hasElements: (): VbaWireValue => ({ t: 'boolean', v: items().length > 0 }),
		getByIndex: ([index]: readonly VbaWireValue[]) => {
			const i = officeIndex(index);
			const entries = items();
			if (i < 0 || i >= entries.length || entries[i] === undefined) throw new VbaHostError(9);
			return wrap(entries[i]);
		},
	};
}
