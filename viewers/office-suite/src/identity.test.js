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
/** The shared user name of the editors (`ooxml-ui/suite`), and an edit made in one of them. */
function store() {
	const listeners = new Set();
	const api = {
		name: '',
		saveOfficeUserName(name) {
			if (name === api.name) return;
			api.name = name;
			for (const listener of [...listeners]) listener({ displayName: name });
		},
		onOfficeProfile(listener) {
			listeners.add(listener);
			return () => listeners.delete(listener);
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
	editors.saveOfficeUserName('Grace');
	assert.equal(settings().authorName, 'Grace');
	editors.saveOfficeUserName('');
	assert.equal(settings().authorName, '');
	assert.equal(editors.name, 'Ada');
	stop();
});

test('a name an editor kept from before stays while nobody is known', () => {
	const editors = store();
	editors.name = 'Kept';
	shareUserName(editors)();
	assert.equal(editors.name, 'Kept');
});
