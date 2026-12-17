import { describe, expect, it } from 'vitest';

import {
	EMPTY_RESOLVED_CUSTOMIZATION,
	isCopyAllowed,
	resolveCustomization,
} from './customization/customization-resolve';
import type { ViewerCustomization } from './customization/customization-types';
import {
	compactMenuSeparators,
	hiddenOverflowMenuEntries,
	isOverflowMenuEntryAvailable,
	OVERFLOW_MENU_ENTRY_IDS,
} from './overflow-menu';
import type { OverflowMenuGate } from './overflow-menu';

const EDITABLE: OverflowMenuGate = { canEdit: true };

function hidden(customization: ViewerCustomization, gate: OverflowMenuGate = EDITABLE): string[] {
	return [...hiddenOverflowMenuEntries(resolveCustomization(customization), gate)];
}

describe('isOverflowMenuEntryAvailable', () => {
	it('offers every entry with no customisation on an editable deck', () => {
		for (const id of OVERFLOW_MENU_ENTRY_IDS) {
			expect(isOverflowMenuEntryAvailable(EMPTY_RESOLVED_CUSTOMIZATION, id, EDITABLE)).toBe(true);
		}
	});

	it('leaves out the commands that change the file on a read-only deck (#1134)', () => {
		const editing = ['versionHistory', 'passwordProtection', 'fontEmbedding'];
		expect(hidden({}, { canEdit: false }).sort()).toStrictEqual(editing.sort());
		expect(hidden({ capabilities: { edit: false } }).sort()).toStrictEqual(editing.sort());
	});

	it('drops an entry whose dialog the host hid (#1134)', () => {
		expect(hidden({ hiddenDialogs: ['passwordProtection', 'signatures'] })).toStrictEqual([
			'passwordProtection',
			'digitalSignatures',
		]);
		expect(hidden({ hiddenDialogs: ['print', 'options'] })).toStrictEqual([
			'print',
			'keyboardShortcuts',
		]);
	});

	it('drops Copy Slide as Image when copying is off (#1135)', () => {
		expect(hidden({ capabilities: { copy: false } })).toStrictEqual(['copyImage']);
	});

	it('drops the export and Save As rows with the export switch', () => {
		const rows = [
			'png',
			'pdf',
			'video',
			'gif',
			'saveAsPptx',
			'saveAsPpsx',
			'saveAsPptm',
			'saveAsPpt',
		];
		expect(hidden({}, { canEdit: true, hiddenActions: ['export'] })).toStrictEqual(rows);
		expect(hidden({ capabilities: { export: false } })).toStrictEqual([...rows, 'copyImage']);
		expect(hidden({ hiddenExportFormats: ['gif'] })).toStrictEqual(['gif']);
	});

	it('drops the accessibility check with its pane and Save as .pptm without macros', () => {
		expect(hidden({ hiddenPanels: ['accessibilityPane'] })).toStrictEqual(['accessibilityCheck']);
		expect(hidden({}, { canEdit: true, hasMacros: false })).toStrictEqual(['saveAsPptm']);
	});
});

describe('isCopyAllowed', () => {
	it('is false only for capabilities.copy: false', () => {
		expect(isCopyAllowed(EMPTY_RESOLVED_CUSTOMIZATION)).toBe(true);
		expect(isCopyAllowed(resolveCustomization({ capabilities: { copy: true } }))).toBe(true);
		expect(isCopyAllowed(resolveCustomization({ capabilities: { copy: false } }))).toBe(false);
	});
});

describe('compactMenuSeparators', () => {
	const isSep = (item: string): boolean => item === '-';

	it('drops leading, trailing and doubled separators', () => {
		expect(compactMenuSeparators(['-', 'a', '-', '-', 'b', '-'], isSep)).toStrictEqual([
			'a',
			'-',
			'b',
		]);
		expect(compactMenuSeparators(['-', '-'], isSep)).toStrictEqual([]);
	});
});
