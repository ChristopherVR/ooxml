/**
 * Settings: the shared `office-ui-options-dialog` (the element PowerPoint's File > Options uses)
 * filled with the suite's categories. Every edit applies at once, as in PowerPoint; Cancel puts
 * back what was set when the dialog opened, and "Reset all settings" restores the defaults,
 * appearance and fonts included.
 */
import { defineOptionsDialog } from 'ooxml-ui/controls';
import { notify } from './ui.js';
import {
	DEFAULT_THEME,
	hasUnsavedThemePreferences,
	onTheme,
	persistThemePreferences,
	setThemePreferences,
	themePreferences,
} from './themes.js';
import {
	fontDownloads,
	hasUnsavedFontDownloads,
	normalizeFontServer,
	persistFontDownloads,
	setFontDownloads,
} from './font-downloads.js';
import {
	displayLanguage,
	hasUnsavedSettings,
	persistSettings,
	resetSettings,
	settings,
	updateSettings,
} from './settings.js';
import { currentProfile } from './profile-state.js';
import { assistantEnabled, isManaged } from './ai/policy.js';
import { connectionLabel, currentConnection, provider } from './ai/providers.js';
import {
	blockSlot,
	settingsCategories,
	settingsDefaults,
	settingsLabels,
	settingsValues,
} from './settings-model.js';
import {
	appearanceBlock,
	assistantPane,
	describeStorage,
	fontServerError,
	fontsPane,
	privacyPane,
	requestStoragePersistence,
} from './settings-panes.js';

let dialog;
let settingsNotice;
const settingsNoticeSlot = 'block-workspace-save';

const cloudLabel = () =>
	globalThis.ooxmlCloudOptions?.label ?? (globalThis.ooxmlOneDriveOptions ? 'OneDrive' : '');

function assistantState() {
	if (!assistantEnabled()) return null;
	const c = currentConnection();
	return { offline: !c || c.provider === 'offline', provider: c ? provider(c.provider).name : '' };
}

/** Put the panes of the open category in their slots. */
function renderSlots() {
	for (const child of [...dialog.children]) if (child !== settingsNotice) child.remove();
	const category = dialog.categories.find(({ id }) => id === dialog.category);
	settingsNotice.slot = category?.sections[0]?.slot ?? `pane-${dialog.category}`;
	renderSettingsSaveStatus();
	switch (dialog.category) {
		case 'general':
			dialog.append(appearanceBlock(blockSlot('appearance')));
			renderThemeSaveStatus();
			break;
		case 'fonts':
			dialog.append(fontsPane('pane-fonts'));
			renderFontSaveStatus();
			break;
		case 'privacy': {
			const element = privacyPane('pane-privacy', {
				assistant: assistantState(),
				cloud: cloudLabel(),
			});
			dialog.append(element);
			void describeStorage(element);
			break;
		}
		case 'assistant':
			dialog.append(
				assistantPane('pane-assistant', { label: connectionLabel(), managed: isManaged() }),
			);
			break;
	}
}

/** The slotted panes' own inputs: theme cards, font choice and server, buttons. */
function onPaneChange(event) {
	const target = event.target;
	if (!(target instanceof HTMLInputElement) || !dialog.contains(target)) return;
	if (target.name === 'mode' || target.name === 'accent') {
		setThemePreferences({ [target.name]: target.value });
		renderThemeSaveStatus();
	}
	if (target.name === 'fonts' || target.name === 'font-server') applyFontChoice();
}

function renderSettingsSaveStatus() {
	const [notice, retry] = settingsNotice.children;
	const pending = hasUnsavedSettings();
	const message = pending
		? 'Could not save workspace settings. Your changes apply in this tab, but may reset when you reload.'
		: '';
	if (notice.textContent !== message) notice.textContent = message;
	if (!pending && retry === document.activeElement)
		dialog.shadowRoot?.querySelector('nav [aria-selected="true"]')?.focus();
	retry.hidden = !pending;
}

function renderThemeSaveStatus() {
	const notice = dialog.querySelector('[data-theme-save-status]');
	const retry = dialog.querySelector('[data-theme-save-retry]');
	if (!notice || !retry) return;
	const pending = hasUnsavedThemePreferences();
	const message = pending
		? 'Could not save the appearance setting. Your choice applies in this tab, but may reset when you reload.'
		: '';
	if (notice.textContent !== message) notice.textContent = message;
	if (!pending && retry === document.activeElement)
		dialog.querySelector('input[name=mode]:checked')?.focus();
	retry.hidden = !pending;
}

function renderFontSaveStatus() {
	const notice = dialog.querySelector('[data-font-save-status]');
	const retry = dialog.querySelector('[data-font-save-retry]');
	if (!notice || !retry) return;
	const pending = hasUnsavedFontDownloads();
	const message = pending
		? 'Could not save the font setting. Your choice applies in this tab, but may reset when you reload.'
		: '';
	if (notice.textContent !== message) notice.textContent = message;
	if (!pending && retry === document.activeElement)
		dialog.querySelector('input[name=fonts]:checked')?.focus();
	retry.hidden = !pending;
}

function applyFontChoice() {
	const mode = dialog.querySelector('input[name=fonts]:checked')?.value;
	const field = dialog.querySelector('input[name=font-server]');
	const error = dialog.querySelector('.settings-error');
	const custom = mode === 'custom';
	if (field) field.closest('.settings-choice').dataset.active = String(custom);
	if (error) error.textContent = '';
	if (!custom) {
		setFontDownloads({ mode });
		renderFontSaveStatus();
		return;
	}
	const message = fontServerError(field?.value ?? '');
	// Until the address is usable the previous choice holds; nothing falls back to Google.
	if (message) {
		if (error && field.value.trim()) error.textContent = message;
		field?.focus();
		return;
	}
	setFontDownloads({ mode, server: normalizeFontServer(field.value) });
	renderFontSaveStatus();
}

function retrySave(button, persist, renderStatus) {
	// WebKit leaves a clicked button unfocused. Keep focus on a failed retry and
	// let the status renderer return it to the setting when the button disappears.
	button.focus({ preventScroll: true });
	persist();
	renderStatus();
}

function onPaneClick(event) {
	const button = event.target.closest?.('button[type=button]');
	if (!button || !dialog.contains(button)) return;
	if (button.dataset.goto) {
		dialog.category = button.dataset.goto;
		dialog.shadowRoot?.querySelector('nav [aria-selected="true"]')?.focus();
	}
	if (button.hasAttribute('data-persist')) void requestStoragePersistence(button);
	if (button.hasAttribute('data-theme-save-retry'))
		retrySave(button, persistThemePreferences, renderThemeSaveStatus);
	if (button.hasAttribute('data-font-save-retry'))
		retrySave(button, persistFontDownloads, renderFontSaveStatus);
	if (button.hasAttribute('data-assistant')) {
		dialog.open = false;
		void import('./ai/chat-dialogs.js')
			.then(({ openPreferences }) => openPreferences())
			.catch(notify);
	}
}

function create() {
	defineOptionsDialog();
	dialog = document.createElement('office-ui-options-dialog');
	dialog.id = 'settings-dialog';
	dialog.heading = 'Settings';
	dialog.live = true;
	dialog.labels = settingsLabels;
	dialog.defaults = settingsDefaults();
	settingsNotice = document.createElement('div');
	settingsNotice.innerHTML =
		'<p class="settings-error" data-workspace-save-status role="status"></p><button type="button" hidden>Retry saving workspace settings</button>';
	settingsNotice.lastElementChild.onclick = (event) =>
		retrySave(event.currentTarget, persistSettings, renderSettingsSaveStatus);
	dialog.append(settingsNotice);
	let snapshot;
	dialog.addEventListener('office-option-input', (event) => {
		updateSettings({ [event.detail.key]: event.detail.value });
		// The privacy overview reflects the linked-content switch beside it.
		if (event.detail.key === 'blockExternalContent') renderSlots();
		else renderSettingsSaveStatus();
	});
	dialog.addEventListener('office-options-category', renderSlots);
	dialog.addEventListener('office-options-reset', () => {
		resetSettings();
		setThemePreferences(DEFAULT_THEME);
		setFontDownloads({ mode: 'google' });
		dialog.values = settingsValues(settings());
		renderSlots();
	});
	dialog.addEventListener('office-options-cancel', () => {
		if (!snapshot) return;
		updateSettings(snapshot.settings);
		setThemePreferences(snapshot.theme);
		setFontDownloads(snapshot.fonts);
	});
	dialog.addEventListener('change', onPaneChange);
	dialog.addEventListener('input', (event) => {
		if (event.target?.name === 'font-server') applyFontChoice();
	});
	dialog.addEventListener('click', onPaneClick);
	dialog.snapshot = () => {
		snapshot = { settings: settings(), theme: themePreferences(), fonts: fontDownloads() };
	};
	document.body.append(dialog);
	// The element picks its native control scheme when it opens; a live theme change updates it.
	onTheme((theme) => {
		dialog.style.colorScheme = theme.mode;
	});
}

/** Open Settings, on `category` when given. */
export function openSettings(category) {
	if (!dialog) create();
	dialog.categories = settingsCategories({
		profileName: currentProfile().name ?? '',
		assistant: assistantEnabled(),
		locale: displayLanguage().lang,
	}).map((category) => {
		const [first, ...rest] = category.sections;
		return first
			? { ...category, sections: [{ ...first, slot: first.slot ?? settingsNoticeSlot }, ...rest] }
			: { ...category, custom: true };
	});
	dialog.values = settingsValues(settings());
	if (category) dialog.category = category;
	dialog.snapshot();
	dialog.show();
	renderSlots();
}
