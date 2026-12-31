import { initialsOf } from '../presence/initials';

/**
 * Office File > Account: the local display profile (name and avatar colour) shared by the suite.
 * Moved from pptx-viewer `render/account.ts`. The profile is cosmetic and local: it is stored on
 * this device only and never sent anywhere, except as the collaborator identity a product passes
 * to a live session the user starts.
 */
export interface OfficeProfile {
	displayName: string;
	/** CSS colour of the avatar bubble, e.g. `'#c2431f'`. */
	avatarColor: string;
	/** Character(s) in the avatar bubble; derived from `displayName` when omitted. */
	initial?: string;
}

export const DEFAULT_OFFICE_PROFILE: OfficeProfile = { displayName: '', avatarColor: '#6366f1' };

/** Suggested avatar colours (indigo, vermilion, cyan, green, amber, pink, slate). */
export const OFFICE_AVATAR_SWATCHES: readonly string[] = [
	'#6366f1',
	'#c2431f',
	'#0891b2',
	'#16a34a',
	'#ca8a04',
	'#db2777',
	'#64748b',
];

/** One key for the whole suite, so Word, PowerPoint, Excel and Visio on one origin share it. */
export const OFFICE_PROFILE_STORAGE_KEY = 'ooxml-office-profile';

export type OfficeProfileChangeEvent = CustomEvent<{ profile: OfficeProfile }>;

const COLOR = /^#[0-9a-f]{6}$/i;

/** Validate untrusted stored data into a profile. */
export function sanitizeOfficeProfile(raw: unknown): OfficeProfile {
	const value = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
	const displayName =
		typeof value.displayName === 'string' ? value.displayName.trim().slice(0, 64) : '';
	const avatarColor =
		typeof value.avatarColor === 'string' && COLOR.test(value.avatarColor)
			? value.avatarColor
			: DEFAULT_OFFICE_PROFILE.avatarColor;
	const initial =
		typeof value.initial === 'string' && value.initial.trim()
			? value.initial.trim().slice(0, 2)
			: undefined;
	return { displayName, avatarColor, ...(initial ? { initial } : {}) };
}

/** The avatar bubble text: explicit initial, else initials of the name, else `?`. */
export function profileInitials(profile: OfficeProfile): string {
	return (profile.initial ?? initialsOf(profile.displayName)).toUpperCase();
}

type StorageLike = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>;
const defaultStorage = (): StorageLike | undefined => {
	try {
		return typeof localStorage === 'undefined' ? undefined : localStorage;
	} catch {
		return undefined;
	}
};

const cleanName = (name: string): string => name.trim().slice(0, 64).trim();

/**
 * What the page knows about the person without storing it, such as the name of the account they
 * signed in with. While `name()` gives one it is the user name; it is never written to the device,
 * so it cannot outlive its session or be taken for a name that somebody typed.
 */
export interface OfficeUserNameSource {
	name(): string;
	/** The user typed another name (`''`: cleared it) in the options of an editor of this page. */
	rename(name: string): void;
}

// On the global: PowerPoint's bundle has its own copy of this module.
const SOURCE: unique symbol = Symbol.for('ooxml-ui.office-user-name') as never;
const page = globalThis as { [SOURCE]?: OfficeUserNameSource | undefined };
const pageName = (): string => cleanName(page[SOURCE]?.name() ?? '');

function readStored(storage: StorageLike | undefined, key: string): OfficeProfile {
	try {
		const raw = storage?.getItem(key);
		return raw ? sanitizeOfficeProfile(JSON.parse(raw)) : { ...DEFAULT_OFFICE_PROFILE };
	} catch {
		return { ...DEFAULT_OFFICE_PROFILE };
	}
}

function store(profile: OfficeProfile, storage: StorageLike | undefined, key: string): void {
	try {
		storage?.setItem(key, JSON.stringify(profile));
	} catch {
		/* Private browsing or quota: the profile stays for this session only. */
	}
}

/**
 * The profile, with the page's own name for the person when it has one; the default when storage is
 * unavailable, empty or corrupt.
 */
export function readOfficeProfile(
	storage: StorageLike | undefined = defaultStorage(),
	key = OFFICE_PROFILE_STORAGE_KEY,
): OfficeProfile {
	const stored = readStored(storage, key);
	const name = key === OFFICE_PROFILE_STORAGE_KEY ? pageName() : '';
	return name ? { ...stored, displayName: name } : stored;
}

/** Dispatched on the window after a change, so every editor of the page follows the profile. */
const CHANGED = 'ooxml-office-profile';

function announce(profile: OfficeProfile): void {
	if (typeof globalThis.dispatchEvent === 'function')
		globalThis.dispatchEvent(new CustomEvent<OfficeProfile>(CHANGED, { detail: profile }));
}

/** Persist the profile on this device. Silently does nothing when storage is unavailable. */
export function writeOfficeProfile(
	profile: OfficeProfile,
	storage: StorageLike | undefined = defaultStorage(),
	key = OFFICE_PROFILE_STORAGE_KEY,
): void {
	const next = sanitizeOfficeProfile(profile);
	if (key !== OFFICE_PROFILE_STORAGE_KEY) {
		store(next, storage, key);
		return;
	}
	// Another colour or initial comes with the name on show, which nobody typed.
	const isRenamed = next.displayName !== readOfficeProfile(storage).displayName;
	store(
		isRenamed ? next : { ...next, displayName: readStored(storage, key).displayName },
		storage,
		key,
	);
	if (isRenamed) page[SOURCE]?.rename(next.displayName);
	announce({ ...next, displayName: pageName() || next.displayName });
}

/** Lets the page name the person (see {@link OfficeUserNameSource}). Returns the stop. */
export function provideOfficeUserName(source: OfficeUserNameSource): () => void {
	page[SOURCE] = source;
	announce(readOfficeProfile());
	return () => {
		if (page[SOURCE] !== source) return;
		page[SOURCE] = undefined;
		announce(readOfficeProfile());
	};
}

/** The source has another name now. `typed` is one the user typed in the page's own settings. */
export function officeUserNameChanged(typed?: string): void {
	const storage = defaultStorage();
	const stored = readStored(storage, OFFICE_PROFILE_STORAGE_KEY);
	if (typed !== undefined && cleanName(typed) !== stored.displayName)
		store({ ...stored, displayName: cleanName(typed) }, storage, OFFICE_PROFILE_STORAGE_KEY);
	announce(readOfficeProfile());
}

/** Calls `listener` after each write of the profile, here or in another tab. Returns the stop. */
export function onOfficeProfile(listener: (profile: OfficeProfile) => void): () => void {
	if (typeof globalThis.addEventListener !== 'function') return () => {};
	const written = (event: Event): void => listener((event as CustomEvent<OfficeProfile>).detail);
	const stored = (event: StorageEvent): void => {
		if (event.key === OFFICE_PROFILE_STORAGE_KEY || event.key === null)
			listener(readOfficeProfile());
	};
	globalThis.addEventListener(CHANGED, written);
	globalThis.addEventListener('storage', stored);
	return () => {
		globalThis.removeEventListener(CHANGED, written);
		globalThis.removeEventListener('storage', stored);
	};
}

/** File > Options > User name: the one name every Office app on this device uses. */
export const officeUserName = (): string => readOfficeProfile().displayName;

export function saveOfficeUserName(name: string): void {
	const profile = readOfficeProfile();
	const displayName = cleanName(name);
	if (displayName !== profile.displayName) writeOfficeProfile({ ...profile, displayName });
}

/** Forget the stored profile. */
export function clearOfficeProfile(
	storage: StorageLike | undefined = defaultStorage(),
	key = OFFICE_PROFILE_STORAGE_KEY,
): void {
	try {
		storage?.removeItem(key);
	} catch {
		/* Nothing stored. */
	}
}
