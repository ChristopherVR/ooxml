// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { clipboardHomeControls, fontHomeControls, paragraphHomeControls } from '../render';
import { registerPptxWebControls } from './index';
import type { RibbonHomeRequestEvent } from './ribbon-home';

beforeAll(registerPptxWebControls);
afterEach(() => document.body.replaceChildren());

const clipboard = {
	editable: true,
	hasSelection: true,
	hasClipboard: true,
	formatPainterActive: false,
	canFormatPaint: true,
	showFormatPainter: true,
};
function mount(tag: 'clipboard' | 'font' | 'paragraph' | 'editing' | 'add-ins', controls = {}) {
	const host = document.createElement(`pptx-ui-ribbon-home-${tag}`);
	host.state = { controls };
	document.body.append(host);
	return host;
}
const button = (host: HTMLElement, id: string) =>
	host.querySelector<HTMLButtonElement>(`[data-ribbon-control="${id}"]`)!;

describe('shared Home controls', () => {
	it('opens Office Add-ins from its own Home group', async () => {
		const host = mount('add-ins');
		const addIns = button(host, 'home.addIns.addIns');
		expect(addIns.closest('[data-ribbon-group]')?.getAttribute('data-ribbon-group')).toBe(
			'home.addIns',
		);
		expect(button(mount('editing'), 'home.addIns.addIns')).toBeNull();
		expect(addIns.textContent).toBe('Add-ins');
		expect(addIns.querySelector('svg path')).toBeTruthy();
		addIns.focus();
		addIns.click();
		await vi.waitFor(() =>
			expect(document.body.querySelector('office-ui-add-ins-dialog')).toBeTruthy(),
		);
	});

	it('renders the clipboard group with public ids and one typed intent per click', () => {
		const host = mount('clipboard', clipboardHomeControls(clipboard));
		const request = vi.fn();
		host.addEventListener('home-request', request);
		expect(host.querySelector('[data-ribbon-group="home.clipboard"]')).toBeTruthy();
		expect(host.querySelectorAll('button')).toHaveLength(4);
		button(host, 'home.clipboard.copy').click();
		expect(request).toHaveBeenCalledOnce();
		expect(request.mock.calls[0][0].detail).toStrictEqual({ id: 'home.clipboard.copy' });
		expect(button(host, 'home.clipboard.formatPainter').dataset.testid).toBe(
			'format-painter-toggle',
		);
		expect(button(host, 'home.clipboard.paste').getAttribute('aria-label')).toBe('Paste');
	});

	it('lays Paste out as a large command beside a stacked Cut, Copy and Format Painter', () => {
		const host = mount('clipboard', clipboardHomeControls(clipboard));
		expect(button(host, 'home.clipboard.paste').dataset.size).toBe('large');
		for (const id of ['cut', 'copy', 'formatPainter']) {
			expect(button(host, `home.clipboard.${id}`).dataset.size).toBeUndefined();
			// Small rows carry a visible caption beside the glyph.
			expect(button(host, `home.clipboard.${id}`).querySelector('.text')!.textContent).not.toBe('');
		}
		const stack = host.querySelector('[data-stack]')!;
		expect([...stack.querySelectorAll('button')].map((b) => b.dataset.ribbonControl)).toStrictEqual(
			['home.clipboard.cut', 'home.clipboard.copy', 'home.clipboard.formatPainter'],
		);
	});

	it('gates paste, cut and copy and rejects disabled intents', () => {
		const host = mount(
			'clipboard',
			clipboardHomeControls({ ...clipboard, editable: false, hasClipboard: false }),
		);
		const request = vi.fn();
		host.addEventListener('home-request', request);
		expect(button(host, 'home.clipboard.paste').disabled).toBeTruthy();
		expect(button(host, 'home.clipboard.cut').disabled).toBeTruthy();
		expect(button(host, 'home.clipboard.copy').disabled).toBeFalsy();
		button(host, 'home.clipboard.paste').click();
		button(host, 'home.clipboard.cut').click();
		expect(request).not.toHaveBeenCalled();
	});

	it('reflects painter state, hides it when unavailable and keeps it armed to cancel', () => {
		const host = mount(
			'clipboard',
			clipboardHomeControls({ ...clipboard, formatPainterActive: true, canFormatPaint: false }),
		);
		const painter = button(host, 'home.clipboard.formatPainter');
		expect(painter.disabled).toBeFalsy();
		expect(painter.getAttribute('aria-pressed')).toBe('true');
		expect(painter.dataset.active).toBe('true');
		host.state = { controls: clipboardHomeControls({ ...clipboard, showFormatPainter: false }) };
		expect(painter.hidden).toBeTruthy();
		host.state = { controls: clipboardHomeControls({ ...clipboard, canFormatPaint: false }) };
		expect(painter.hidden).toBeFalsy();
		expect(painter.disabled).toBeTruthy();
		expect(painter.dataset.active).toBe('false');
	});

	it('reflects pressed font and alignment state only when the host supplies it', () => {
		const font = mount(
			'font',
			fontHomeControls({
				enabled: true,
				bold: true,
				italic: false,
				underline: false,
				strikethrough: false,
				shadow: false,
			}),
		);
		expect(button(font, 'home.font.bold').getAttribute('aria-pressed')).toBe('true');
		expect(button(font, 'home.font.italic').getAttribute('aria-pressed')).toBe('false');
		expect(button(font, 'home.font.increaseFontSize').hasAttribute('aria-pressed')).toBeFalsy();
		expect(font.querySelectorAll('.cluster')).toHaveLength(3);
		const paragraph = mount('paragraph', paragraphHomeControls({ enabled: true }));
		expect(button(paragraph, 'home.paragraph.alignLeft').hasAttribute('aria-pressed')).toBeFalsy();
		paragraph.state = { controls: paragraphHomeControls({ enabled: true, align: 'center' }) };
		expect(button(paragraph, 'home.paragraph.alignCenter').getAttribute('aria-pressed')).toBe(
			'true',
		);
		expect(button(paragraph, 'home.paragraph.alignLeft').getAttribute('aria-pressed')).toBe(
			'false',
		);
	});

	it('translates labels, keeps independent instances and survives reconnects without duplicates', () => {
		const first = mount('editing');
		const second = mount('editing');
		first.state = {
			controls: {},
			translate: (key) => (key === 'pptx.editing.find' ? 'Zoek' : key),
		};
		expect(button(first, 'home.editing.find').title).toBe('Zoek');
		expect(button(second, 'home.editing.find').title).toBe('Find');
		const stable = button(first, 'home.editing.find');
		first.remove();
		document.body.append(first);
		expect(first.querySelectorAll('button')).toHaveLength(3);
		expect(button(first, 'home.editing.find')).toBe(stable);
		const request = vi.fn();
		first.addEventListener('home-request', request);
		stable.click();
		expect(request).toHaveBeenCalledOnce();
	});

	it('keeps text selection on pointer press and Space or Enter away from slide shortcuts', () => {
		const host = mount(
			'font',
			fontHomeControls({
				enabled: true,
				bold: false,
				italic: false,
				underline: false,
				strikethrough: false,
				shadow: false,
			}),
		);
		const press = new MouseEvent('mousedown', { bubbles: true, cancelable: true });
		button(host, 'home.font.bold').dispatchEvent(press);
		expect(press.defaultPrevented).toBeTruthy();
		const outer = vi.fn();
		document.addEventListener('keydown', outer);
		button(host, 'home.font.bold').dispatchEvent(
			new KeyboardEvent('keydown', { key: ' ', bubbles: true }),
		);
		document.removeEventListener('keydown', outer);
		expect(outer).not.toHaveBeenCalled();
	});
});

describe('controls the selection disagrees on', () => {
	const flags = { bold: true, italic: true, underline: false, strikethrough: false, shadow: false };

	it('half presses a toggle, says so, and tells the host with the click', () => {
		const controls = fontHomeControls({ enabled: true, ...flags });
		const mixed = { ...controls['home.font.bold'], pressed: 'mixed', description: 'Mixed' };
		const host = mount('font', { ...controls, 'home.font.bold': mixed });
		const request = vi.fn();
		host.addEventListener('home-request', (event) =>
			request((event as RibbonHomeRequestEvent).detail),
		);
		const bold = button(host, 'home.font.bold');
		expect(bold.getAttribute('aria-pressed')).toBe('mixed');
		expect(bold.getAttribute('aria-description')).toBe('Mixed');
		bold.click();
		button(host, 'home.font.italic').click();
		expect(request.mock.calls).toEqual([
			[{ id: 'home.font.bold', mixed: true }],
			[{ id: 'home.font.italic' }],
		]);
	});
});
