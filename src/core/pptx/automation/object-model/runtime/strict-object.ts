import { unsupported } from '../errors';

/** `members`, read-only, where a name that is not one of them is an error instead of undefined. */
export function strictObject<T extends object>(name: string, members: T): Readonly<T> {
	return new Proxy(Object.freeze(members), {
		get(target, member) {
			// Not a promise, so `await` hands the object back.
			if (typeof member === 'symbol' || member in target || member === 'then')
				return Reflect.get(target, member);
			throw unsupported(`${name}.${member} is not supported by this object model`);
		},
	});
}
