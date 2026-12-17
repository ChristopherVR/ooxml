/**
 * File > Info on a read-only deck: the shared `customizeBackstageCards` gate drops the
 * cards that change the file (Protect Presentation, Embed Fonts, Version History), for
 * the binding's own edit state and for `capabilities.edit: false`, as the overflow menu does.
 */
import type { ViewerCustomization } from 'ooxml-ui/pptx';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import {
	ViewerCustomizationState,
	customizationContext,
} from '../../../state/viewer-customization.svelte';
import FileTab from './FileTab.svelte';

let cleanup: (() => void) | undefined;
afterEach(() => {
	cleanup?.();
	cleanup = undefined;
});

function cards(
	page: 'Info' | 'Save As',
	props: { readOnly?: boolean; hasMacros?: boolean },
	customization: ViewerCustomization = {},
): string[] {
	cleanup?.();
	const target = document.createElement('div');
	document.body.appendChild(target);
	const state = new ViewerCustomizationState(customization);
	const noop = vi.fn();
	const instance = mount(FileTab, {
		target,
		props: {
			onclose: noop,
			oncreatepresentation: noop,
			ondownload: noop,
			ondownloadppsx: noop,
			ondownloadpptm: noop,
			ondownloadppt: noop,
			hasMacros: props.hasMacros ?? false,
			...(props.readOnly === undefined ? {} : { readOnly: props.readOnly }),
		},
		context: customizationContext(state),
	});
	cleanup = () => {
		unmount(instance);
		target.remove();
		state.destroy();
	};
	[...target.querySelectorAll<HTMLButtonElement>('nav button')]
		.find((button) => button.textContent?.trim() === page)
		?.click();
	flushSync();
	return [...target.querySelectorAll('.actions button strong')].map(
		(node) => node.textContent?.trim() ?? '',
	);
}

describe('file > Info cards on a read-only deck', () => {
	it('keeps every Info card on an editable deck', () => {
		expect(cards('Info', {})).toStrictEqual([
			'Protect Presentation',
			'Inspect Presentation',
			'Embed Fonts',
			'Digital Signatures',
			'Version History',
		]);
	});

	it('drops the commands that change the file when the deck is read-only', () => {
		const readOnly = ['Inspect Presentation', 'Digital Signatures'];
		expect(cards('Info', { readOnly: true })).toStrictEqual(readOnly);
		expect(cards('Info', {}, { capabilities: { edit: false } })).toStrictEqual(readOnly);
	});

	it('offers Save as .pptm only for a deck with macros', () => {
		expect(cards('Save As', { hasMacros: false })).not.toContain('Macro-Enabled Presentation');
		expect(cards('Save As', { hasMacros: true })).toContain('Macro-Enabled Presentation');
	});
});
