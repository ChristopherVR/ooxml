import { $, escape, choose } from './ui.js';
import { icon } from './icons.js';
import {
	currentProfile,
	profiles,
	initials,
	profilePhoto,
	updateProfile,
	createAndSelectProfile,
	selectProfile,
	onProfile,
} from './profile-state.js';

/**
 * A profile's picture: the photo, or the initials drawn by CSS. It is decorative, so the initials
 * are not text: the controls it sits in are named by the profile's name, never by its initials.
 */
export function avatar(p, large = false) {
	const photo = profilePhoto(p);
	return `<span class="avatar${large ? ' avatar-large' : ''}" aria-hidden="true"${photo ? '' : ` data-initials="${escape(initials(p.name))}"`}>${photo ? `<img src="${photo}" alt="" />` : ''}</span>`;
}

export function mountProfile({ beforeSwitch, changed }) {
	const menu = $('account-menu');
	const workspace = $('workspace-menu');
	let switching = false;
	async function switchTo(id) {
		if (id === currentProfile().id || switching) return;
		switching = true;
		const feedback = workspace.querySelector('.account-feedback');
		feedback.hidden = true;
		feedback.textContent = '';
		let savesFinished = false;
		try {
			await beforeSwitch();
			savesFinished = true;
			selectProfile(id);
		} catch (error) {
			switching = false;
			if (!savesFinished && error?.name === 'AbortError') return;
			feedback.textContent = savesFinished
				? 'Could not switch workspaces on this device. Try again.'
				: 'Could not save your open documents before switching workspaces. Save them and try again.';
			feedback.hidden = false;
			return;
		}
		location.replace(`${location.pathname}${location.search}#/`);
		location.reload();
	}
	function render(p) {
		$('profile-toggle').innerHTML = avatar(p);
		$('profile-toggle').setAttribute('aria-label', `Account manager for ${p.name}`);
		$('workspace-name').textContent = p.organization;
		$('welcome').textContent = 'Create something new, or pick up where you left off.';
		$('workspace-status').textContent = `${p.organization} · This device`;
		menu.innerHTML = `<div class="account-topline"><span>OOXML Office</span><span class="local-label">Local profile</span></div>
		<div class="account-identity">${avatar(p, true)}<div><h2>${escape(p.name)}</h2><p>${escape(p.email || 'No connected account')}</p>${p.title ? `<p>${escape(p.title)}</p>` : ''}<button class="text-link" data-profile-edit>View my profile</button></div></div>
		<div class="account-workspace">${icon('folder')}<div><strong>${escape(p.organization)}</strong><small>Files stored on this device</small></div></div>
		<div class="account-actions"><button data-workspace-switch>${icon('folder')}Switch workspace</button><button data-appearance>${icon('settings')}Appearance & themes</button></div>
		<p class="account-feedback" role="alert" hidden></p><p class="account-footnote">Local profiles keep separate libraries in this browser. They are not secured sign-in accounts.</p>`;
		workspace.innerHTML = `<div class="workspace-menu-heading"><h2>Switch workspace</h2><p>Each local profile has its own library and Teams workspace.</p></div><div class="profile-switcher">${profiles()
			.map(
				(other) =>
					`<button data-switch-profile="${other.id}" ${other.id === p.id ? 'aria-current="true"' : ''}>${avatar(other)}<span><strong>${escape(other.organization)}</strong><small>${escape(other.name)}</small></span><span>${other.id === p.id ? 'Active' : 'Switch'}</span></button>`,
			)
			.join(
				'',
			)}<button data-profile-add>${icon('add')}Add a local workspace</button></div><p class="account-feedback" role="alert" hidden></p>`;
		changed?.(p);
	}
	onProfile(render);
	menu.addEventListener('toggle', () =>
		$('profile-toggle').setAttribute('aria-expanded', String(menu.matches(':popover-open'))),
	);
	document.addEventListener('click', (event) => {
		const b = event.target.closest('button');
		if (!b) return;
		if (b.hasAttribute('data-workspace-switch')) {
			menu.hidePopover();
			workspace.showPopover();
		}
		if (b.hasAttribute('data-profile-edit')) {
			menu.hidePopover();
			edit();
		}
		if (b.hasAttribute('data-profile-add')) {
			workspace.hidePopover();
			add();
		}
		if (b.hasAttribute('data-appearance')) {
			menu.hidePopover();
			$('theme-picker').click();
		}
		if (b.dataset.switchProfile) void switchTo(b.dataset.switchProfile);
	});
	function edit() {
		const p = currentProfile();
		let photo = profilePhoto(p);
		const form = document.createElement('form');
		form.className = 'profile-form';
		form.innerHTML = `<div class="profile-form-identity"><div id="photo-preview">${avatar(p, true)}</div><div><label class="photo-label" for="profile-photo">Change photo</label><input id="profile-photo" class="sr-only" name="photo" type="file" accept="image/png,image/jpeg,image/webp" /><p class="photo-help">JPG, PNG or WebP, up to 8 MB</p><button type="button" class="text-link" data-remove-photo>Remove photo</button></div></div>
		<div class="profile-fields"><label>Display name<input name="name" value="${escape(p.name)}" maxlength="80" required autocomplete="name" /></label><label>Email address<input name="email" type="email" value="${escape(p.email)}" maxlength="160" autocomplete="email" /><small>Contact information, not a sign-in.</small></label><label>Workspace name<input name="organization" value="${escape(p.organization)}" maxlength="100" required /><small>The name shown in your sidebar.</small></label><label>Job title (optional)<input name="title" value="${escape(p.title)}" maxlength="100" /></label></div>
		<p class="profile-privacy">Your display name is also used in Teams. Your email and photo stay in this browser.</p><p class="form-error" role="alert"></p><div class="form-footer"><button type="button" data-cancel>Cancel</button><button class="primary">Save profile</button></div>`;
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
				updateProfile({ ...Object.fromEntries(new FormData(form)), photo });
			} catch {
				feedback.textContent = 'Could not save your profile on this device. Try again.';
				return;
			}
			$('dialog').close();
		};
		choose('My profile', form);
	}
	function add() {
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
					: 'Could not save your open documents before creating a workspace. Save them and try again.';
				if (!form.contains(document.activeElement)) submit.focus();
				return;
			}
			location.replace(`${location.pathname}${location.search}#/`);
			location.reload();
		};
	}
}
