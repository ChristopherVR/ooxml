/** The profile and new-workspace forms, loaded when one of them is first opened. */
import { $, escape, choose } from './ui.js';
import { avatar, unsavedFeedback } from './profile.js';
import { person } from './identity.js';
import {
	createAndSelectProfile,
	currentProfile,
	isNamed,
	profilePhoto,
	updateProfile,
} from './profile-state.js';

export function editProfile() {
	const p = currentProfile();
	let photo = profilePhoto(p);
	// The account's name stays the account's: saving a photo must not make it the profile's own.
	const lentName = isNamed(p) ? '' : person().name;
	const form = document.createElement('form');
	form.className = 'profile-form';
	form.innerHTML = `<div class="profile-form-identity"><div id="photo-preview">${avatar(p, true)}</div><div><label class="photo-label" for="profile-photo">Change photo</label><input id="profile-photo" class="sr-only" name="photo" type="file" accept="image/png,image/jpeg,image/webp" /><p class="photo-help">JPG, PNG or WebP, up to 8 MB</p><button type="button" class="text-link" data-remove-photo>Remove photo</button></div></div>
	<div class="profile-fields"><label>Display name<input name="name" value="${escape(person().name)}" maxlength="80" required autocomplete="name" /></label><label>Email address<input name="email" type="email" value="${escape(p.email)}" maxlength="160" autocomplete="email" /><small>Contact information, not a sign-in.</small></label><label>Workspace name<input name="organization" value="${escape(p.organization)}" maxlength="100" required /><small>The name shown in your sidebar.</small></label><label>Job title (optional)<input name="title" value="${escape(p.title)}" maxlength="100" /></label></div>
	<p class="profile-privacy">Your display name is also used in Teams, and signs your comments and changes in every app. Your email and photo stay in this browser.</p><p class="form-error" role="alert"></p><div class="form-footer"><button type="button" data-cancel>Cancel</button><button class="primary">Save profile</button></div>`;
	let photoLoading = false;
	const submit = form.querySelector('.form-footer .primary');
	const feedback = form.querySelector('.form-error');
	const preview = form.querySelector('#photo-preview');
	const field = form.querySelector('[name=photo]');
	const photoError = 'Could not read the photo. Try again with a PNG, JPEG or WebP up to 8 MB.';
	field.onchange = async () => {
		const file = field.files[0];
		if (!file) return;
		photoLoading = true;
		submit.disabled = true;
		try {
			if (
				!['image/png', 'image/jpeg', 'image/webp'].includes(file.type) ||
				file.size > 8 * 1024 * 1024
			) {
				feedback.textContent = photoError;
				return;
			}
			const candidate = await new Promise((resolve, reject) => {
				const reader = new FileReader();
				reader.onload = () => resolve(reader.result);
				reader.onerror = reader.onabort = reject;
				reader.readAsDataURL(file);
			});
			const image = new Image();
			image.src = candidate;
			await image.decode();
			const canvas = document.createElement('canvas');
			const ratio = Math.min(1, 256 / Math.max(image.naturalWidth, image.naturalHeight));
			canvas.width = Math.max(1, Math.round(image.naturalWidth * ratio));
			canvas.height = Math.max(1, Math.round(image.naturalHeight * ratio));
			canvas.getContext('2d').drawImage(image, 0, 0, canvas.width, canvas.height);
			photo = canvas.toDataURL('image/png');
			preview.innerHTML = avatar({ ...p, photo }, true);
			feedback.textContent = '';
		} catch {
			feedback.textContent = photoError;
		} finally {
			photoLoading = false;
			submit.disabled = false;
			field.value = '';
		}
	};
	form.querySelector('[data-remove-photo]').onclick = () => {
		if (photoLoading) return;
		photo = '';
		preview.innerHTML = avatar({ ...p, photo }, true);
	};
	form.querySelector('[data-cancel]').onclick = () => $('dialog').close();
	form.onsubmit = (event) => {
		event.preventDefault();
		if (photoLoading) return;
		const name = form.elements.namedItem('name');
		if (!name.value.trim()) {
			feedback.textContent = 'Enter a display name.';
			name.focus();
			return;
		}
		try {
			const values = Object.fromEntries(new FormData(form));
			if (values.name.trim() === lentName) values.name = p.name;
			updateProfile({ ...values, photo });
		} catch {
			feedback.textContent = 'Could not save your profile on this device. Try again.';
			return;
		}
		$('dialog').close();
	};
	choose('My profile', form);
}

export function addProfile(beforeSwitch) {
	const form = document.createElement('form');
	form.innerHTML =
		'<p>Create a separate local library and Teams workspace. Your current files remain in your existing profile.</p><label>Profile name<input name="name" required maxlength="80" placeholder="e.g. Personal or Design studio" /></label><p class="form-error" role="alert"></p><button class="primary">Create profile</button>';
	const field = form.querySelector('input');
	const feedback = form.querySelector('.form-error');
	const submit = form.querySelector('button');
	const modal = choose('Add a local profile', form);
	form.onsubmit = async (event) => {
		event.preventDefault();
		if (submit.disabled) return;
		const name = field.value.trim();
		if (!name) {
			feedback.textContent = 'Enter a profile name.';
			field.focus();
			return;
		}
		feedback.textContent = '';
		submit.disabled = true;
		let savesFinished = false;
		try {
			await beforeSwitch();
			if (!modal.open || !form.isConnected) return;
			savesFinished = true;
			createAndSelectProfile(name);
		} catch (error) {
			if (!modal.open || !form.isConnected) return;
			submit.disabled = false;
			if (!savesFinished && error?.name === 'AbortError') return;
			feedback.textContent = savesFinished
				? 'Could not create a workspace on this device. Try again.'
				: unsavedFeedback(error, 'creating a workspace');
			if (!form.contains(document.activeElement)) submit.focus();
			return;
		}
		location.replace(`${location.pathname}${location.search}#/`);
		location.reload();
	};
}
