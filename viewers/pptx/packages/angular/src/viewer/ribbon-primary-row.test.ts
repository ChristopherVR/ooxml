import { resolveCustomization } from 'ooxml-ui/pptx';
import { describe, expect, it } from 'vitest';

import { visibleOverflowItems } from './ribbon-primary-row.component';

describe('visibleOverflowItems', () => {
	it('includes the export rows when hiddenActions is omitted (backward-compatible default)', () => {
		const keys = visibleOverflowItems(undefined).map((item) => item.key);
		expect(keys).toStrictEqual(
			expect.arrayContaining(['png', 'pdf', 'video', 'gif', 'save', 'print', 'info', 'a11y']),
		);
	});

	it('drops the export and Save As rows when "export" is hidden, leaving unrelated rows', () => {
		const keys = visibleOverflowItems(['export']).map((item) => item.key);
		expect(keys).not.toContain('png');
		expect(keys).not.toContain('pdf');
		expect(keys).not.toContain('video');
		expect(keys).not.toContain('gif');
		// Save As writes a copy of the deck, so it follows the export switch in every binding.
		expect(keys).not.toContain('save');
		expect(keys).toContain('print');
		expect(keys[0]).not.toMatch(/^---/);
	});

	it('leaves the export rows when an unrelated action is hidden', () => {
		const keys = visibleOverflowItems(['share']).map((item) => item.key);
		expect(keys).toContain('png');
	});

	it('includes the save-as variants, copy-as-image, and every File/Options action React exposes', () => {
		const keys = visibleOverflowItems(undefined, undefined, true, true).map((item) => item.key);
		expect(keys).toStrictEqual(
			expect.arrayContaining([
				'savePpsx',
				'savePptm',
				'savePpt',
				'copyImg',
				'shortcuts',
				'versionHistory',
				'passwordProtection',
				'fontEmbedding',
				'digitalSignatures',
			]),
		);
	});

	it('offers Save as .pptm only for a deck with macros, as React and Vue do', () => {
		const keys = (hasMacros: boolean) =>
			visibleOverflowItems(undefined, undefined, true, hasMacros).map((item) => item.key);
		expect(keys(false)).not.toContain('savePptm');
		expect(keys(false)).toContain('savePpt');
		expect(keys(true)).toContain('savePptm');
	});

	it('leaves out the commands that change the file on a read-only deck (#1134)', () => {
		const editing = ['passwordProtection', 'fontEmbedding', 'versionHistory'];
		for (const keys of [
			visibleOverflowItems(undefined, undefined, false).map((item) => item.key),
			visibleOverflowItems(undefined, resolveCustomization({ capabilities: { edit: false } })).map(
				(item) => item.key,
			),
		]) {
			for (const key of editing) {
				expect(keys).not.toContain(key);
			}
			expect(keys).toContain('info');
			expect(keys).toContain('digitalSignatures');
			expect(keys.join(',')).not.toMatch(/---\d,---/);
			expect(keys.at(-1)).not.toMatch(/^---/);
		}
	});

	it('drops the entries whose dialogs the host hid (#1134)', () => {
		const keys = visibleOverflowItems(
			undefined,
			resolveCustomization({ hiddenDialogs: ['passwordProtection', 'signatures'] }),
		).map((item) => item.key);
		expect(keys).not.toContain('passwordProtection');
		expect(keys).not.toContain('digitalSignatures');
		expect(keys).toContain('fontEmbedding');
	});

	it('drops Copy Slide as Image when copying is off (#1135)', () => {
		const keys = visibleOverflowItems(
			undefined,
			resolveCustomization({ capabilities: { copy: false } }),
		).map((item) => item.key);
		expect(keys).not.toContain('copyImg');
	});
});
