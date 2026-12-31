const key = 'ooxml-suite-profiles-v1';
const changed = new EventTarget();
/** What a profile is called until the person names it. */
const UNNAMED = 'Your profile';
export const isNamed = (profile) => Boolean(profile?.name) && profile.name !== UNNAMED;
const validId = (id) => typeof id === 'string' && /^[\w-]{1,100}$/u.test(id);
function readProfiles() {
	const raw = localStorage.getItem(key);
	if (raw === null) return;
	const saved = JSON.parse(raw);
	if (
		!Array.isArray(saved?.profiles) ||
		!saved.profiles.length ||
		!saved.profiles.every((p) => validId(p?.id) && typeof p.name === 'string') ||
		new Set(saved.profiles.map((p) => p.id)).size !== saved.profiles.length
	)
		throw new Error('Could not read local profiles.');
	if (!saved.profiles.some((p) => p.id === saved.active)) saved.active = saved.profiles[0].id;
	return saved;
}
let state;
try {
	state = readProfiles();
} catch {}
if (!state) {
	let id;
	try {
		id = localStorage.getItem('suite-user-id');
	} catch {}
	state = {
		active: 'default',
		profiles: [
			{
				id: 'default',
				userId: validId(id) ? id : crypto.randomUUID(),
				name: UNNAMED,
				email: '',
				organization: 'Personal workspace',
				title: '',
				photo: '',
			},
		],
	};
	// Never replace an unreadable registry with the fallback profile.
	try {
		if (localStorage.getItem(key) === null) localStorage.setItem(key, JSON.stringify(state));
	} catch {}
}
export const profiles = () => state.profiles.map((p) => ({ ...p }));
export const currentProfile = () => ({ ...state.profiles.find((p) => p.id === state.active) });
export const documentDatabase = () =>
	state.active === 'default' ? 'ooxml-suite-documents' : `ooxml-suite-documents-${state.active}`;
export const teamsWorkspace = () =>
	state.active === 'default' ? 'office-suite' : `suite-${state.active}`;
export const initials = (name) =>
	name
		.trim()
		.split(/\s+/u)
		.slice(0, 2)
		.map((s) => s[0])
		.join('')
		.toUpperCase();
export const profilePhoto = (p) =>
	typeof p.photo === 'string' &&
	/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/u.test(p.photo)
		? p.photo
		: '';
function persist(next, active = next.active) {
	localStorage.setItem(key, JSON.stringify(next));
	// Editing a profile must not switch this open library or override another tab's choice.
	state = { ...next, active };
	changed.dispatchEvent(new Event('change'));
}
export function updateProfile(values) {
	const name = String(values.name ?? '')
		.trim()
		.slice(0, 80);
	if (!name) throw new Error('Enter a display name.');
	const p = {
		...currentProfile(),
		name,
		email: String(values.email ?? '')
			.trim()
			.slice(0, 160),
		organization:
			String(values.organization ?? '')
				.trim()
				.slice(0, 100) || 'Personal workspace',
		title: String(values.title ?? '')
			.trim()
			.slice(0, 100),
		photo: profilePhoto(values),
	};
	const latest = readProfiles() ?? state;
	if (!latest.profiles.some((existing) => existing.id === p.id))
		throw new Error('Profile not found.');
	persist(
		{
			...latest,
			profiles: latest.profiles.map((existing) => (existing.id === p.id ? p : existing)),
		},
		p.id,
	);
}
export function createAndSelectProfile(name) {
	name = name.trim().slice(0, 80);
	if (!name) throw new Error('Enter a profile name.');
	const p = {
		id: crypto.randomUUID(),
		userId: crypto.randomUUID(),
		name,
		organization: 'Personal workspace',
		email: '',
		title: '',
		photo: '',
	};
	const latest = readProfiles() ?? state;
	persist({ active: p.id, profiles: [...latest.profiles, p] });
}
export function selectProfile(id) {
	const latest = readProfiles() ?? state;
	if (!latest.profiles.some((p) => p.id === id)) throw new Error('Profile not found.');
	persist({ ...latest, active: id });
}
export function onProfile(listener) {
	const handle = () => listener(currentProfile());
	changed.addEventListener('change', handle);
	handle();
	return () => changed.removeEventListener('change', handle);
}
