import assert from 'node:assert/strict';
import { beforeEach, test } from 'node:test';

const saved = new Map();
globalThis.localStorage = {
	getItem: (key) => saved.get(key) ?? null,
	setItem: (key, value) => void saved.set(key, String(value)),
	removeItem: (key) => void saved.delete(key),
};
const { accountIdentity, followAccount, onPerson, person, personName } =
	await import('./identity.js');
const { updateProfile } = await import('./profile-state.js');
const { settings, updateSettings } = await import('./settings.js');
const { shareUserName } = await import('./user-name.js');

/** A signed-out provider whose account the test changes. */
function provider() {
	let current = null;
	const listeners = new Set();
	return {
		account: () => current,
		subscribe: (listener) => {
			listeners.add(listener);
			return () => listeners.delete(listener);
		},
		set(next) {
			current = next;
			for (const listener of listeners) listener();
		},
	};
}
/**
 * The shared user name of `ooxml-ui/suite`: `stored` is what the device keeps, `name` what the
 * editors of the page show, and `type` an edit in the options of one of them.
 */
function store(stored = '') {
	let source;
	const api = {
		stored,
		get name() {
			return source?.name() || api.stored;
		},
		provideOfficeUserName(next) {
			source = next;
			return () => (source = undefined);
		},
		officeUserNameChanged(typed) {
			if (typed !== undefined) api.stored = typed;
		},
		type(name) {
			if (name === api.name) return;
			api.stored = name;
			source?.rename(name);
		},
	};
	return api;
}

beforeEach(() => {
	updateProfile({ name: 'Your profile' });
	updateSettings({ authorName: '' });
});

test('the placeholder of a new profile is no name', () => {
	assert.equal(person().name, 'Your profile');
	assert.equal(personName(), '');
});

test('the signed-in account names an unnamed profile, and signing out takes it back', () => {
	const cloud = provider();
	const stop = followAccount(cloud);
	const names = [];
	const stopPerson = onPerson((p) => names.push(p.name));
	cloud.set({ name: 'Ada Lovelace', email: 'ada@example.com' });
	assert.equal(personName(), 'Ada Lovelace');
	assert.equal(person().email, 'ada@example.com');
	assert.equal(person().isSignedIn, true);
	cloud.set(null);
	assert.deepEqual(names, ['Your profile', 'Ada Lovelace', 'Your profile']);
	stopPerson();
	stop();
});

test('a name the person entered wins over the account', () => {
	const cloud = provider();
	const stop = followAccount(cloud);
	cloud.set({ name: 'Ada Lovelace' });
	updateProfile({ name: 'Ada' });
	assert.equal(personName(), 'Ada');
	cloud.set(null);
	stop();
});

test('an unknown account or an address gives no name to sign with', () => {
	assert.deepEqual(accountIdentity({ name: 'Microsoft account' }), { name: '', email: '' });
	assert.deepEqual(accountIdentity({ name: 'ada@example.com' }), {
		name: '',
		email: 'ada@example.com',
	});
	assert.deepEqual(accountIdentity(null), { name: '', email: '' });
});

test('the editors get the name of the account, then of the profile, then of the setting', () => {
	const cloud = provider();
	const editors = store();
	const stopAccount = followAccount(cloud);
	const stop = shareUserName(editors);
	assert.equal(editors.name, '');
	cloud.set({ name: 'Ada Lovelace' });
	assert.equal(editors.name, 'Ada Lovelace');
	updateProfile({ name: 'Ada' });
	assert.equal(editors.name, 'Ada');
	updateSettings({ authorName: 'A. L.' });
	assert.equal(editors.name, 'A. L.');
	cloud.set(null);
	stop();
	stopAccount();
});

test('a name typed in the options of an editor becomes the setting, and clearing it undoes that', () => {
	const editors = store();
	updateProfile({ name: 'Ada' });
	const stop = shareUserName(editors);
	editors.type('Grace');
	assert.equal(settings().authorName, 'Grace');
	editors.type('');
	assert.equal(settings().authorName, '');
	assert.equal(editors.name, 'Ada');
	stop();
});

test('a name an editor kept from before stays while nobody is known', () => {
	const editors = store('Kept');
	const stop = shareUserName(editors);
	assert.equal(editors.name, 'Kept');
	assert.equal(settings().authorName, '');
	stop();
});

test('the name of an account is never stored, so the next account gets its own', () => {
	const cloud = provider();
	const editors = store();
	const stopAccount = followAccount(cloud);
	const stop = shareUserName(editors);
	cloud.set({ name: 'Ada Lovelace' });
	assert.equal(editors.name, 'Ada Lovelace');
	assert.equal(editors.stored, '');
	cloud.set(null);
	assert.equal(editors.name, '');
	cloud.set({ name: 'Bob Example' });
	assert.equal(editors.name, 'Bob Example');
	assert.equal(settings().authorName, '');
	cloud.set({ name: 'bob@example.com' });
	assert.equal(editors.name, '');
	cloud.set(null);
	stop();
	stopAccount();
});

test('a typed setting reaches the apps outside the suite', () => {
	updateSettings({ authorName: 'Grace' });
	const editors = store();
	const stop = shareUserName(editors);
	assert.equal(editors.stored, 'Grace');
	updateSettings({ authorName: '' });
	assert.equal(editors.stored, '');
	stop();
});
