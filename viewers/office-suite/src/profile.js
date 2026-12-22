import { $, escape, task } from './ui.js';
import { icon } from './icons.js';
import {
	currentProfile,
	profiles,
	initials,
	profilePhoto,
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

/** Why the open documents could not be saved before `action`, and what helps. */
export const unsavedFeedback = (error, action) =>
	error?.incomplete
		? `${error.incomplete} did not finish loading, so it cannot be saved. Close that presentation, then try again.`
		: `Could not save your open documents before ${action}. Save them and try again.`;

/** Opens a form of `profile-forms.js`, unless another dialog opened while it loaded. */
const showForm = (show) =>
	task(async () => {
		const forms = await import('./profile-forms.js');
		if (!$('dialog').open) show(forms);
	});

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
				: unsavedFeedback(error, 'switching workspaces');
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
			showForm((forms) => forms.editProfile());
		}
		if (b.hasAttribute('data-profile-add')) {
			workspace.hidePopover();
			showForm((forms) => forms.addProfile(beforeSwitch));
		}
		if (b.hasAttribute('data-appearance')) {
			menu.hidePopover();
			$('theme-picker').click();
		}
		if (b.dataset.switchProfile) void switchTo(b.dataset.switchProfile);
	});
}
