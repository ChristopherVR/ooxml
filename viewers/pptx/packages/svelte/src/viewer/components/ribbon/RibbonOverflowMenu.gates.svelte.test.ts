/**
 * #1134 / #1135: the "More options" menu leaves out what the host's
 * customisation and a read-only deck do not allow, through the shared
 * `hiddenOverflowMenuEntries`.
 */
import type { ViewerCustomization } from 'ooxml-ui/pptx';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { ExportUiState } from '../../export/export-ui.svelte';
import {
	ViewerCustomizationState,
	customizationContext,
} from '../../state/viewer-customization.svelte';
import RibbonOverflowMenu from './RibbonOverflowMenu.svelte';

let cleanup: (() => void) | undefined;
afterEach(() => {
	cleanup?.();
	cleanup = undefined;
});

function labels(
	customization: ViewerCustomization = {},
	canEdit = true,
	extra: Record<string, unknown> = {},
): string[] {
	cleanup?.();
	const target = document.createElement('div');
	document.body.appendChild(target);
	const state = new ViewerCustomizationState(customization);
	const instance = mount(RibbonOverflowMenu, {
		target,
		props: {
			exportUi: { exporting: false } as unknown as ExportUiState,
			oninfo: vi.fn(),
			ona11y: vi.fn(),
			onshortcuts: vi.fn(),
			onversionhistory: vi.fn(),
			onprotect: vi.fn(),
			onfonts: vi.fn(),
			onsignatures: vi.fn(),
			canEdit,
			onsaveppsx: vi.fn(),
			onsavepptm: vi.fn(),
			onsaveppt: vi.fn(),
			...extra,
		},
		context: customizationContext(state),
	});
	cleanup = () => {
		unmount(instance);
		target.remove();
		state.destroy();
	};
	target.querySelector<HTMLButtonElement>('[aria-label="More actions"]')?.click();
	flushSync();
	const menu = target.querySelector('[role="menu"]')!;
	// A filtered menu never starts with, or doubles, a separator.
	const kinds = Array.from(menu.children).map((child) =>
		child.classList.contains('pptx-svelte-overflow-sep') ? 'sep' : 'item',
	);
	expect(kinds[0]).toBe('item');
	expect(kinds.join(',')).not.toContain('sep,sep');
	return Array.from(menu.querySelectorAll('[role="menuitem"]')).map(
		(item) => item.textContent?.trim() ?? '',
	);
}

const EDITING = ['Protect Presentation', 'Embed Fonts', 'Version History'];

describe('ribbonOverflowMenu gates', () => {
	it('offers the editing commands on an editable deck', () => {
		expect(labels()).toStrictEqual(expect.arrayContaining([...EDITING, 'Copy Slide as Image']));
	});

	it('leaves out the commands that change the file on a read-only deck', () => {
		for (const items of [labels({}, false), labels({ capabilities: { edit: false } })]) {
			for (const label of EDITING) {
				expect(items).not.toContain(label);
			}
			expect(items).toContain('Document Properties');
			expect(items).toContain('Digital Signatures');
		}
	});

	it('drops the entries whose dialogs the host hid', () => {
		const items = labels({ hiddenDialogs: ['passwordProtection', 'signatures'] });
		expect(items).not.toContain('Protect Presentation');
		expect(items).not.toContain('Digital Signatures');
		expect(items).toContain('Embed Fonts');
	});

	it('drops Copy Slide as Image when copying is off', () => {
		expect(labels({ capabilities: { copy: false } })).not.toContain('Copy Slide as Image');
	});

	it('offers Save as .pptm only for a deck with macros, as React and Vue do', () => {
		expect(labels()).not.toContain('Save as Macro-Enabled (.pptm)');
		expect(labels({}, true, { hasMacros: true })).toContain('Save as Macro-Enabled (.pptm)');
	});

	it('keeps the other entries when the host hid export, as the other bindings do', () => {
		const items = labels({}, true, { hiddenActions: ['export'], hasMacros: true });
		expect(items).not.toContain('Save as Slide Show (.ppsx)');
		expect(items).not.toContain('Save as Macro-Enabled (.pptm)');
		expect(items).toContain('Document Properties');
		expect(items).toContain('Copy Slide as Image');
	});
});
