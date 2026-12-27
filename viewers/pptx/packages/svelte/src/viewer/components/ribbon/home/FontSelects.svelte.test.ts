import { createRibbonControlIcon, registerPptxWebControls } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { describe, expect, it, vi } from 'vitest';

import type { EditorState } from '../../../editor/editor-state.svelte';
import FontFormattingGroup from './FontFormattingGroup.svelte';
import FontPickerGroup from './FontPickerGroup.svelte';

registerPptxWebControls();

const text = {
	id: 'text',
	type: 'text',
	text: 'Hello',
	x: 0,
	y: 0,
	width: 100,
	height: 40,
	textStyle: { fontFamily: 'Calibri', fontSize: 54 },
} as PptxElement;

type Field = HTMLElement & { value: string };

function picker(target: HTMLElement, kind: 'family' | 'size'): Field {
	return target.querySelector<Field>(`pptx-ui-select[data-font-picker="${kind}"]`)!;
}

function choose(select: Field, value: string): void {
	select.value = value;
	select.dispatchEvent(new Event('change', { bubbles: true }));
}

describe('shared font controls in Svelte', () => {
	it('offers real weight faces and patches Medium and regular family choices', async () => {
		const patchSelectedText = vi.fn();
		const target = document.createElement('div');
		document.body.append(target);
		const instance = mount(FontPickerGroup, {
			target,
			props: {
				editor: {
					editable: true,
					selectedElements: [],
					selectedElement: { ...text, textStyle: { fontFamily: 'DM Sans' } },
					patchSelectedText,
					theme: {
						fontScheme: {
							majorFont: { latin: 'DM Sans' },
							minorFont: { latin: 'ADLaM Display' },
						},
					},
				} as unknown as EditorState,
			},
		});
		try {
			flushSync();
			const select = picker(target, 'family');
			const families = Array.from(select.querySelectorAll('option'), (row) => row.value);
			for (const family of ['DM Sans', 'DM Sans Light', 'DM Sans Medium', 'DM Sans SemiBold']) {
				expect(families).toContain(family);
			}
			expect(families).not.toContain('DM Sans Regular');
			expect(families).toContain('ADLaM Display');
			expect(families).not.toContain('ADLaM Display Medium');
			choose(select, 'DM Sans Medium');
			choose(select, 'DM Sans');
			expect(patchSelectedText).toHaveBeenCalledTimes(2);
			expect(patchSelectedText.mock.calls[0][0](text).textStyle.fontFamily).toBe('DM Sans Medium');
			expect(patchSelectedText.mock.calls[1][0](text).textStyle.fontFamily).toBe('DM Sans');
		} finally {
			await unmount(instance);
			target.remove();
		}
	});

	it('joins disabled formatting actions over their shared canonical artwork', async () => {
		const target = document.createElement('div');
		document.body.append(target);
		const instance = mount(FontFormattingGroup, {
			target,
			props: {
				editor: {
					editable: false,
					selectedElements: [],
					selectedElement: text,
				} as unknown as EditorState,
			},
		});
		flushSync();
		for (const control of ['bold', 'italic', 'increaseFontSize', 'decreaseFontSize']) {
			const button = target.querySelector<HTMLButtonElement>(
				`[data-ribbon-control="home.font.${control}"]`,
			)!;
			expect(button.disabled).toBeTruthy();
			expect(button.querySelector('svg')?.innerHTML.replaceAll('<!---->', '')).toBe(
				createRibbonControlIcon(document, `home.font.${control}`).innerHTML,
			);
			expect(button.parentElement?.dataset.pptxChrome).toBe('control-cluster');
		}
		await unmount(instance);
		target.remove();
	});

	it('renders the pickers on the shared select and hooks, inside the Font group the tab draws', async () => {
		const target = document.createElement('div');
		document.body.append(target);
		const editor = {
			editable: true,
			selectedElements: [],
			selectedElement: text,
		} as unknown as EditorState;
		const instance = mount(FontPickerGroup, { target, props: { editor } });
		flushSync();
		// The fields are the first row of the Font group the tab draws, not a group of their own.
		expect(target.querySelectorAll('[data-ribbon-group]')).toHaveLength(0);
		expect(picker(target, 'family').dataset.ribbonControl).toBe('home.font.fontFamily');
		expect(picker(target, 'size').dataset.ribbonControl).toBe('home.font.fontSize');
		expect(picker(target, 'family').getAttribute('variant')).toBe('ribbon-font');
		// 54px is 40.5pt: a decimal outside the presets stays displayed.
		expect(picker(target, 'size').value).toBe('40.5');
		await unmount(instance);
		target.remove();
	});

	it('converts one preset size edit from points to pixels', async () => {
		const patchSelectedText = vi.fn();
		const target = document.createElement('div');
		document.body.append(target);
		const instance = mount(FontPickerGroup, {
			target,
			props: {
				editor: {
					editable: true,
					selectedElements: [],
					selectedElement: text,
					patchSelectedText,
				} as unknown as EditorState,
			},
		});
		flushSync();
		choose(picker(target, 'size'), '24');
		expect(patchSelectedText).toHaveBeenCalledOnce();
		expect(patchSelectedText.mock.calls[0][0](text).textStyle.fontSize).toBe(32);
		await unmount(instance);
		target.remove();
	});

	it('forwards a font-family choice once with theme metadata preserved', async () => {
		const patchSelectedText = vi.fn();
		const target = document.createElement('div');
		document.body.append(target);
		const editor = {
			editable: true,
			selectedElements: [],
			selectedElement: text,
			patchSelectedText,
			theme: { fontScheme: { minorFont: { latin: 'Calibri' } } },
		} as unknown as EditorState;
		const instance = mount(FontPickerGroup, { target, props: { editor } });
		flushSync();
		const groups = picker(target, 'family').querySelectorAll('optgroup');
		expect(groups[0].label).toBe('Theme fonts');
		choose(picker(target, 'family'), 'Arial');
		expect(patchSelectedText).toHaveBeenCalledOnce();
		expect(patchSelectedText.mock.calls[0][0](text).textStyle.fontFamily).toBe('Arial');
		await unmount(instance);
		target.remove();
	});

	it('disables both pickers without a text selection', async () => {
		const target = document.createElement('div');
		document.body.append(target);
		const editor = {
			editable: true,
			selectedElements: [],
			selectedElement: undefined,
		} as unknown as EditorState;
		const instance = mount(FontPickerGroup, { target, props: { editor } });
		flushSync();
		expect(picker(target, 'family').hasAttribute('disabled')).toBeTruthy();
		expect(picker(target, 'size').hasAttribute('disabled')).toBeTruthy();
		await unmount(instance);
		target.remove();
	});
});

it('leaves the size field empty where the runs have several sizes', () => {
	const run = (words: string, fontSize: number) => ({ text: words, style: { fontSize } });
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(FontPickerGroup, {
		target,
		props: {
			editor: {
				editable: true,
				selectedElements: [],
				selectedElement: { ...text, textSegments: [run('a', 24), run('b', 32)] },
			} as unknown as EditorState,
		},
	});
	try {
		flushSync();
		expect(picker(target, 'size').value).toBe('');
	} finally {
		void unmount(instance);
		target.remove();
	}
});
