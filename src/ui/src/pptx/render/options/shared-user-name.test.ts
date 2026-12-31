// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it } from 'vitest';
import { officeUserName, saveOfficeUserName } from '../../../chrome/account-profile';
import { readStoredViewerPrefs, writeStoredViewerPrefs } from '../viewer-prefs-storage';
import { createViewerOptionsStore } from './viewer-options-store';

beforeEach(() => localStorage.clear());
afterEach(() => localStorage.clear());

it('moves the name PowerPoint kept for itself to the shared profile, once', () => {
	writeStoredViewerPrefs({ options: { general: { userName: 'Ada' } } });
	expect(createViewerOptionsStore().getOptions().general.userName).toBe('Ada');
	expect(officeUserName()).toBe('Ada');
	expect(readStoredViewerPrefs().options?.general?.userName).toBeUndefined();
});

it('does not bring a cleared name back', () => {
	saveOfficeUserName('Ada');
	const store = createViewerOptionsStore();
	store.setValue('advanced', 'showGrid', true);
	expect(store.getOptions().general.userName).toBe('Ada');
	saveOfficeUserName('');
	expect(createViewerOptionsStore().getOptions().general.userName).toBe('');
	expect(officeUserName()).toBe('');
});

it("keeps the person's name over the default of a host", () => {
	saveOfficeUserName('Ada');
	const store = createViewerOptionsStore();
	store.setConstraints({ defaults: { 'general.userName': 'Host' } });
	expect(store.getOptions().general.userName).toBe('Ada');
});
