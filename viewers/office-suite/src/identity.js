/**
 * Who is working in the suite: the local profile, completed by the account the person signed in to
 * the host's cloud storage with. A profile nobody has named yet is "Your profile", which is a label
 * for the account menu and never a name to sign comments, changes or messages with.
 */
import { currentProfile, isNamed, onProfile } from './profile-state.js';

/** Names providers give when they know that someone signed in, but not who. */
const ANONYMOUS_ACCOUNTS = new Set(['Microsoft account']);
const isAddress = (text) => /^[^\s@]+@[^\s@]+$/u.test(text);

let account = null;
const changed = new EventTarget();

/** `{ name, email }` of a provider's account, each `''` when it is unknown. */
export function accountIdentity(value) {
	const text = (field) => (typeof value?.[field] === 'string' ? value[field].trim() : '');
	const name = text('name');
	const known = name && !ANONYMOUS_ACCOUNTS.has(name);
	// Some sign-ins only know the address. It stays contact information: a file that is passed on
	// must not carry it as the author unless the person chose it as their name.
	return {
		name: known && !isAddress(name) ? name.slice(0, 80) : '',
		email: text('email') || (isAddress(name) ? name : ''),
	};
}

/** The profile as it is shown: what the person entered, else what their account says. */
export function person() {
	const profile = currentProfile();
	const identity = accountIdentity(account);
	return {
		...profile,
		name: isNamed(profile) ? profile.name : identity.name || profile.name,
		email: profile.email || identity.email,
		isSignedIn: account !== null,
	};
}

/** The person's name, or `''` while neither the profile nor an account gives one. */
export function personName() {
	const { name } = person();
	return isNamed({ name }) ? name : '';
}

/** Runs `listener` now and whenever the profile or the signed-in account changes. */
export function onPerson(listener) {
	const handle = () => listener(person());
	const stop = onProfile(handle);
	changed.addEventListener('change', handle);
	return () => {
		stop();
		changed.removeEventListener('change', handle);
	};
}

/** Follows the sign-in of the host's file provider (OneDrive or its own cloud). */
export function followAccount(provider) {
	if (typeof provider?.account !== 'function') return () => {};
	const read = () => {
		const next = provider.account() ?? null;
		if (JSON.stringify(next) === JSON.stringify(account)) return;
		account = next;
		changed.dispatchEvent(new Event('change'));
	};
	read();
	return provider.subscribe?.(read) ?? (() => {});
}
