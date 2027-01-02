/* oxlint-disable eslint/one-var -- independent per-test locals, not intended as one statement */
import { mount } from '@vue/test-utils';
import type { PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';
import { nextTick } from 'vue';

import NotesPanel from './NotesPanel.vue';

function makeSlide(overrides: Partial<PptxSlide> = {}): PptxSlide {
	return {
		id: 'slide1',
		rId: 'rId2',
		slideNumber: 1,
		elements: [],
		...overrides,
	};
}

/** The shared toolbar's open shadow root. */
function toolbarRoot(wrapper: ReturnType<typeof mount>) {
	return wrapper.get('pptx-ui-notes-toolbar').element.shadowRoot!;
}

/** The toolbar rich/plain toggle button (labelled "Plain editor" when rich is active). */
function toggleButton(wrapper: ReturnType<typeof mount>) {
	return toolbarRoot(wrapper).querySelector<HTMLButtonElement>('.mode');
}

describe('notesPanel', () => {
	it('defaults to the rich contentEditable editor and seeds it from notes', async () => {
		const wrapper = mount(NotesPanel, {
			props: { slide: makeSlide({ notes: 'Remember quarterly goals.' }) },
		});
		await nextTick();
		const rich = wrapper.get('.pptx-vue-notes-rich');
		expect(rich.attributes('contenteditable')).toBe('true');
		expect(rich.element.innerHTML).toContain('Remember quarterly goals.');
	});

	it('honours rich notesSegments when present', async () => {
		const wrapper = mount(NotesPanel, {
			props: {
				slide: makeSlide({
					notes: 'Bold note',
					notesSegments: [{ text: 'Bold note', style: { bold: true } }],
				}),
			},
		});
		await nextTick();
		expect(wrapper.get('.pptx-vue-notes-rich').element.innerHTML).toContain('font-weight:700');
	});

	it('toggles to a plain textarea and emits the committed text', async () => {
		const wrapper = mount(NotesPanel, {
			props: { slide: makeSlide({ notes: 'old' }) },
		});
		await nextTick();

		toggleButton(wrapper)?.click();
		await nextTick();

		const textarea = wrapper.get('textarea');
		expect((textarea.element as HTMLTextAreaElement).value).toBe('old');

		(textarea.element as HTMLTextAreaElement).value = 'new notes text';
		await textarea.trigger('change');

		const emitted = wrapper.emitted('update');
		expect(emitted).toBeTruthy();
		expect(emitted?.at(-1)?.[0]).toBe('new notes text');
		// The plain edit also hands over its (plain) segments, replacing stale rich ones.
		expect(emitted?.at(-1)?.[1]).toStrictEqual([{ text: 'new notes text', style: {} }]);
	});

	it('shows the notes of a read-only deck without letting them be changed', async () => {
		const wrapper = mount(NotesPanel, {
			props: { slide: makeSlide({ notes: '' }), readonly: true },
		});
		await nextTick();
		expect(wrapper.find('pptx-ui-notes-toolbar').exists()).toBeFalsy();
		const textarea = wrapper.get('textarea');
		expect(textarea.element.readOnly).toBeTruthy();
		expect(textarea.element.placeholder).toBe('No notes');
		const rich = wrapper.get('.pptx-vue-notes-rich');
		expect(rich.attributes('contenteditable')).toBe('false');
		rich.element.textContent = 'typed';
		await rich.trigger('blur');
		expect(wrapper.emitted('update')).toBeUndefined();
	});

	it('re-seeds the rich editor when the active slide changes', async () => {
		const wrapper = mount(NotesPanel, {
			props: { slide: makeSlide({ id: 'a', notes: 'first' }) },
		});
		await nextTick();
		expect(wrapper.get('.pptx-vue-notes-rich').element.innerHTML).toContain('first');

		await wrapper.setProps({ slide: makeSlide({ id: 'b', notes: 'second' }) });
		await nextTick();
		expect(wrapper.get('.pptx-vue-notes-rich').element.innerHTML).toContain('second');
	});

	it('shows notes changed elsewhere, and a blur without an edit emits nothing', async () => {
		const wrapper = mount(NotesPanel, { props: { slide: makeSlide({ notes: 'Old notes' }) } });
		await nextTick();
		await wrapper.setProps({ slide: makeSlide({ notes: 'From the Notes Page' }) });
		await nextTick();
		const rich = wrapper.get('.pptx-vue-notes-rich');
		expect(rich.element.textContent).toBe('From the Notes Page');
		await rich.trigger('blur');
		toggleButton(wrapper)?.click();
		await nextTick();
		await wrapper.get('textarea').trigger('blur');
		expect(wrapper.emitted('update')).toBeUndefined();
	});

	it('does not write typed notes into another presentation', async () => {
		const wrapper = mount(NotesPanel, {
			props: { slide: makeSlide({ id: 'a', notes: 'old' }), deckLoad: 1 },
		});
		await nextTick();
		const rich = wrapper.get('.pptx-vue-notes-rich');
		rich.element.innerHTML = 'Typed';
		await rich.trigger('input');
		await wrapper.setProps({ slide: makeSlide({ id: 'a', notes: 'its own' }), deckLoad: 2 });
		await nextTick();
		await rich.trigger('blur');
		expect(rich.element.textContent).toBe('its own');
		expect(wrapper.emitted('update')).toBeUndefined();
	});

	it.each(['rich', 'plain'])(
		'commits %s notes to their own slide when another one comes up without a blur',
		async (mode) => {
			const wrapper = mount(NotesPanel, { props: { slide: makeSlide({ id: 'a', notes: 'old' }) } });
			await nextTick();
			if (mode === 'plain') {
				toggleButton(wrapper)?.click();
				await nextTick();
				await wrapper.get('textarea').setValue('Typed');
			} else {
				const rich = wrapper.get('.pptx-vue-notes-rich');
				rich.element.innerHTML = 'Typed';
				await rich.trigger('input');
			}
			await wrapper.setProps({ slide: makeSlide({ id: 'b', notes: 'other' }) });
			expect(wrapper.emitted('update')).toStrictEqual([['Typed', expect.any(Array), 'a']]);
		},
	);

	it('falls back to a disabled textarea when no slide is selected', () => {
		const wrapper = mount(NotesPanel, { props: { slide: undefined } });
		const textarea = wrapper.get('textarea');
		expect((textarea.element as HTMLTextAreaElement).disabled).toBeTruthy();
		// The toolbar is hidden with no slide to format.
		expect(wrapper.find('.pptx-vue-notes-toolbar').exists()).toBeFalsy();
	});

	it('reflects the controlled expanded prop and emits toggle on header click', async () => {
		const wrapper = mount(NotesPanel, { props: { slide: makeSlide(), expanded: true } });
		const header = wrapper.get('.pptx-vue-notes-header');
		expect(header.attributes('aria-expanded')).toBe('true');

		await header.trigger('click');
		// Collapse state is host-owned: the click emits `toggle` instead of
		// flipping locally (the footer strip is always visible).
		expect(wrapper.emitted('toggle')).toBeTruthy();
		expect(header.attributes('aria-expanded')).toBe('true');

		await wrapper.setProps({ expanded: false });
		expect(header.attributes('aria-expanded')).toBe('false');
	});

	it('suppresses the collapsible header when embedded, still rendering the body', async () => {
		const wrapper = mount(NotesPanel, {
			props: { slide: makeSlide({ notes: 'hi' }), expanded: true, embedded: true },
		});
		await nextTick();
		expect(wrapper.find('.pptx-vue-notes-header').exists()).toBeFalsy();
		expect(wrapper.find('.pptx-vue-notes-body').isVisible()).toBeTruthy();
	});

	it('drives the shared toolbar: canonical labels, disabled plain mode and one link intent', async () => {
		const wrapper = mount(NotesPanel, {
			props: { slide: makeSlide({ notes: 'abc' }) },
			attachTo: document.body,
		});
		await nextTick();
		const root = toolbarRoot(wrapper);
		expect(toggleButton(wrapper)?.textContent).toBe('Plain editor');
		expect(root.querySelector('button[aria-label="Increase indent"]')).not.toBeNull();
		expect(root.querySelector('button[aria-label="Decrease indent"]')).not.toBeNull();
		const bold = root.querySelector<HTMLButtonElement>('button[aria-label="Bold"]')!;
		expect(bold.disabled).toBeFalsy();

		// A link intent inserts an anchor at the editor selection and commits it.
		const editor = wrapper.get('.pptx-vue-notes-rich').element;
		const range = document.createRange();
		range.selectNodeContents(editor);
		range.collapse(false);
		document.getSelection()?.removeAllRanges();
		document.getSelection()?.addRange(range);
		wrapper.get('pptx-ui-notes-toolbar').element.dispatchEvent(
			new CustomEvent('notes-request', {
				detail: { kind: 'link', url: 'https://example.com', text: 'Docs' },
				bubbles: true,
			}),
		);
		expect(editor.querySelector('a')?.getAttribute('href')).toBe('https://example.com');

		toggleButton(wrapper)?.click();
		await nextTick();
		expect(toggleButton(wrapper)?.textContent).toBe('Rich editor');
		expect(bold.disabled).toBeTruthy();
		wrapper.unmount();
	});

	it('commits the rich segments with the text on blur so formatting survives', async () => {
		const wrapper = mount(NotesPanel, { props: { slide: makeSlide({ notes: 'x' }) } });
		await nextTick();
		const rich = wrapper.get('.pptx-vue-notes-rich');
		rich.element.innerHTML = '<strong>Bold</strong> note';

		await rich.trigger('blur');

		const last = wrapper.emitted('update')!.at(-1)!;
		expect(last[0]).toBe('Bold note');
		expect(last[1]).toStrictEqual(
			expect.arrayContaining([expect.objectContaining({ text: 'Bold', style: { bold: true } })]),
		);
	});
});

describe('notesPanel with an equation', () => {
	const slide = makeSlide({
		notes: 'If [Equation]',
		notesSegments: [
			{ text: 'If ', style: {} },
			{ text: '[Equation]', style: {}, equationXml: { 'm:oMath': { 'm:r': { 'm:t': 'x' } } } },
		],
	});

	it('explains it below the field, which the field names', async () => {
		const wrapper = mount(NotesPanel, { props: { slide } });
		await nextTick();
		const rich = wrapper.get('.pptx-vue-notes-rich');
		const edit = wrapper.get(`#${rich.attributes('aria-describedby')}`).text();
		toggleButton(wrapper)?.click();
		await nextTick();
		const plain = wrapper.get('.pptx-vue-notes-textarea');
		const kept = wrapper.get(`#${plain.attributes('aria-describedby')}`).text();
		expect(kept).not.toBe(edit);
		await wrapper.setProps({ slide: makeSlide({ notes: 'If [Equation]' }) });
		expect(plain.attributes('aria-describedby')).toBeUndefined();
	});
});
