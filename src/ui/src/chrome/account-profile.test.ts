import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	OFFICE_PROFILE_STORAGE_KEY,
	officeUserName,
	officeUserNameChanged,
	onOfficeProfile,
	provideOfficeUserName,
	readOfficeProfile,
	saveOfficeUserName,
	writeOfficeProfile,
} from './account-profile';

const stops: (() => void)[] = [];
const stored = () => JSON.parse(localStorage.getItem(OFFICE_PROFILE_STORAGE_KEY) ?? 'null');
/** A page that knows the person by `known.name`. */
function page(name: string) {
	const known = { name };
	const rename = vi.fn<(name: string) => void>();
	stops.push(provideOfficeUserName({ name: () => known.name, rename }));
	return { known, rename };
}

afterEach(() => {
	for (const stop of stops.splice(0)) stop();
	localStorage.clear();
});

describe('the user name of a page that knows the person', () => {
	it('is used without being stored, and is gone with its session', () => {
		const heard: string[] = [];
		stops.push(onOfficeProfile(({ displayName }) => heard.push(displayName)));
		const { known } = page('Ada');
		expect(officeUserName()).toBe('Ada');
		expect(stored()).toBeNull();
		known.name = '';
		officeUserNameChanged();
		expect(officeUserName()).toBe('');
		expect(heard).toEqual(['Ada', '']);
	});

	it('is not taken for a typed one when the avatar changes', () => {
		const { rename } = page('Ada');
		writeOfficeProfile({ ...readOfficeProfile(), avatarColor: '#16a34a' });
		expect(stored()).toEqual({ displayName: '', avatarColor: '#16a34a' });
		expect(rename).not.toHaveBeenCalled();
	});

	it('gives way to a typed one, and is back at once when that is cleared', () => {
		const { known, rename } = page('Ada');
		rename.mockImplementation((name) => (known.name = name || 'Ada'));
		saveOfficeUserName('Grace');
		expect([officeUserName(), stored().displayName]).toEqual(['Grace', 'Grace']);
		saveOfficeUserName('');
		expect([officeUserName(), stored().displayName]).toEqual(['Ada', '']);
	});

	it('leaves the stored name for when the page knows nobody', () => {
		saveOfficeUserName('Kept');
		const { known } = page('');
		expect(officeUserName()).toBe('Kept');
		known.name = 'Ada';
		expect(officeUserName()).toBe('Ada');
		expect(stored().displayName).toBe('Kept');
	});
});
