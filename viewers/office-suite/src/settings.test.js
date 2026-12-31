import assert from 'node:assert/strict';
import { test } from 'node:test';

import {
	DEFAULT_SETTINGS,
	SETTINGS_KEY,
	authorName,
	displayLanguage,
	editorLocale,
	editorRadius,
	externalContentOption,
	hasUnsavedSettings,
	normalizeSettings,
	onSettings,
	persistSettings,
	resetSettings,
	ribbonShown,
	settings,
	updateSettings,
} from './settings.js';
import { settingsCategories, settingsDefaults } from './settings-model.js';

test('the defaults leave every editor on its own choice', () => {
	assert.deepEqual(settings(), DEFAULT_SETTINGS);
	assert.equal(editorLocale(), undefined);
	assert.equal(externalContentOption(), undefined);
	assert.equal(editorRadius(), '4px');
});

test('saved values are checked: wrong types, unknown choices and keys fall back', () => {
	assert.deepEqual(
		normalizeSettings({
			locale: 'xx',
			corners: 'blob',
			showRibbon: 'no',
			measurementUnit: 'centimetres',
			authorName: '  Ada\nLovelace  ',
			extra: 1,
		}),
		{ ...DEFAULT_SETTINGS, measurementUnit: 'centimetres', authorName: 'Ada Lovelace' },
	);
	assert.equal(normalizeSettings({ authorName: 'x'.repeat(200) }).authorName.length, 80);
	assert.deepEqual(normalizeSettings('nonsense'), DEFAULT_SETTINGS);
});

test('Word and PowerPoint have separate thumbnail defaults and honour the previous switch', () => {
	assert.equal(DEFAULT_SETTINGS.showWordThumbnails, false);
	assert.equal(DEFAULT_SETTINGS.showThumbnails, true);
	for (const value of [true, false]) {
		assert.equal(normalizeSettings({ showThumbnails: value }).showWordThumbnails, value);
		assert.equal(
			normalizeSettings({ showThumbnails: value, showWordThumbnails: !value }).showWordThumbnails,
			!value,
		);
	}
});

test('updates notify with the changed keys only, and reset restores the defaults', () => {
	const seen = [];
	const stop = onSettings((_next, keys) => seen.push(keys));
	updateSettings({ locale: 'de', showRibbon: true });
	updateSettings({ locale: 'de' });
	assert.deepEqual(seen, [['locale']]);
	assert.equal(editorLocale(), 'de');
	updateSettings({ blockExternalContent: true, corners: 'square' });
	assert.equal(externalContentOption(), false);
	assert.equal(editorRadius(), '0px');
	resetSettings();
	assert.deepEqual(settings(), DEFAULT_SETTINGS);
	stop();
});

test('Simple view holds every ribbon back, whatever the Ribbon switch says', () => {
	// Simple view is the suite's default; an unknown stored value falls back to it.
	assert.equal(DEFAULT_SETTINGS.layout, 'simple');
	assert.equal(ribbonShown(DEFAULT_SETTINGS), false);
	const office = { ...DEFAULT_SETTINGS, layout: 'office' };
	assert.equal(ribbonShown(office), true);
	assert.equal(ribbonShown({ ...office, showRibbon: false }), false);
	assert.equal(normalizeSettings({ layout: 'compact' }).layout, 'simple');
	assert.equal(normalizeSettings({ layout: 'office' }).layout, 'office');
	// PowerPoint's ribbon mode is remembered; its full-screen mode is Simple view, never stored.
	assert.equal(DEFAULT_SETTINGS.ribbonDisplay, 'always');
	assert.equal(normalizeSettings({ ribbonDisplay: 'tabs' }).ribbonDisplay, 'tabs');
	assert.equal(normalizeSettings({ ribbonDisplay: 'fullScreen' }).ribbonDisplay, 'always');
});

test('the author is the setting, else the profile name, else nothing', () => {
	assert.equal(authorName('Grace', { ...DEFAULT_SETTINGS, authorName: 'Ada' }), 'Ada');
	assert.equal(authorName(' Grace ', DEFAULT_SETTINGS), 'Grace');
	assert.equal(authorName('', DEFAULT_SETTINGS), undefined);
});

test('every row of the dialog edits a real setting, and Assistant shows only when enabled', () => {
	const categories = settingsCategories({ profileName: 'Ada' });
	const keys = categories.flatMap((c) => c.sections.flatMap((s) => s.controls.map((x) => x.key)));
	assert.deepEqual(new Set(keys), new Set(Object.keys(settingsDefaults())));
	assert.equal(new Set(keys).size, keys.length);
	assert.deepEqual(
		categories.map((c) => c.id),
		['general', 'view', 'language', 'fonts', 'privacy'],
	);
	assert.match(JSON.stringify(categories), /signed-in account \(Ada\)/);
	assert.equal(settingsCategories({ assistant: true }).at(-1).id, 'assistant');
});

test('the display language gives the page language and direction', () => {
	assert.deepEqual(displayLanguage({ locale: 'auto' }), { lang: 'en', dir: 'ltr' });
	assert.deepEqual(displayLanguage({ locale: 'fr' }), { lang: 'fr', dir: 'ltr' });
	assert.deepEqual(displayLanguage({ locale: 'zh-CN' }), { lang: 'zh-CN', dir: 'ltr' });
	assert.deepEqual(displayLanguage({ locale: 'ja' }), { lang: 'ja', dir: 'ltr' });
	assert.deepEqual(displayLanguage({ locale: 'ko' }), { lang: 'ko', dir: 'ltr' });
	assert.deepEqual(displayLanguage({ locale: 'ar' }), { lang: 'ar', dir: 'rtl' });
});

test('a failed write leaves live preferences retryable without repeating the change', (t) => {
	const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'localStorage');
	let fail = true;
	let kept;
	Object.defineProperty(globalThis, 'localStorage', {
		configurable: true,
		value: {
			setItem(key, value) {
				assert.equal(key, SETTINGS_KEY);
				if (fail) throw new Error('storage rejected a write');
				kept = JSON.parse(value);
			},
		},
	});
	t.after(() => {
		resetSettings();
		if (descriptor) Object.defineProperty(globalThis, 'localStorage', descriptor);
		else delete globalThis.localStorage;
	});

	const changes = [];
	const stop = onSettings((_next, keys) => changes.push(keys));
	t.after(stop);
	updateSettings({ locale: 'fr', reduceMotion: true });
	assert.equal(editorLocale(), 'fr');
	assert.equal(hasUnsavedSettings(), true);
	persistSettings();
	assert.equal(kept, undefined);
	assert.deepEqual(changes, [['locale', 'reduceMotion']]);
	fail = false;
	persistSettings();
	assert.equal(hasUnsavedSettings(), false);
	assert.equal(kept.locale, 'fr');
	assert.equal(kept.reduceMotion, true);
	assert.equal(changes.length, 1);

	fail = true;
	updateSettings({ locale: 'de' });
	assert.equal(hasUnsavedSettings(), true);
	updateSettings({ locale: 'fr' });
	assert.equal(hasUnsavedSettings(), false);
	fail = false;
});
