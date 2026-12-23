// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { loadEditorStrings, STRINGS } from 'ooxml-core/xlsx/ui';
import { createTestContext, waitForDialog } from '../commands/test-support';
import { loadDialog } from './on-demand';
import { registerRuleDialogs } from './register-rules';

afterEach(() => {
	document.body.innerHTML = '';
	vi.restoreAllMocks();
});

/** A dialog's code that arrives when the test says so. */
function slow() {
	const opened = vi.fn();
	let arrive = () => {};
	let fail = () => {};
	const code = new Promise<{ open: typeof opened }>((resolve, reject) => {
		arrive = () => resolve({ open: opened });
		fail = () => reject(new TypeError('Failed to fetch dynamically imported module'));
	});
	return { opened, arrive, fail, load: vi.fn(() => code) };
}

function setup() {
	const ctx = createTestContext();
	const field = document.createElement('input');
	ctx.root.append(field);
	const typed: string[] = [];
	field.addEventListener('keydown', ({ key }) => typed.push(key));
	const press = (key: string) => {
		const event = new KeyboardEvent('keydown', {
			key,
			bubbles: true,
			composed: true,
			cancelable: true,
		});
		field.dispatchEvent(event);
		return event.defaultPrevented;
	};
	return { ctx, typed, press };
}

describe('loading a dialog when it is first opened', () => {
	it('opens it once for a double click', async () => {
		const { ctx } = setup();
		const { load, opened, arrive } = slow();
		const open = async () => (await loadDialog(ctx, load))?.open();
		const clicks = [open(), open()];
		arrive();
		await Promise.all(clicks);
		expect(load).toHaveBeenCalledTimes(1);
		expect(opened).toHaveBeenCalledTimes(1);
		await open();
		expect(opened).toHaveBeenCalledTimes(2);
	});

	it('opens one dialog through the registry too', async () => {
		const { ctx } = setup();
		registerRuleDialogs(ctx);
		void ctx.dialogs.open('hyperlink');
		void ctx.dialogs.open('hyperlink');
		await waitForDialog(ctx, 'hyperlink');
		await new Promise((resolve) => setTimeout(resolve));
		expect(ctx.root.querySelectorAll('[data-dialog="hyperlink"]')).toHaveLength(1);
	});

	it('keeps what is typed meanwhile out of the sheet, and Escape gives up', async () => {
		const { ctx, typed, press } = setup();
		const { load, opened, arrive } = slow();
		const open = async () => (await loadDialog(ctx, load))?.open();
		const first = open();
		expect(press('a')).toBe(true);
		expect(typed).toEqual([]);
		press('Escape');
		await first;
		expect(press('b')).toBe(false);
		expect(typed).toEqual(['b']);
		arrive();
		await open();
		expect(opened).toHaveBeenCalledTimes(1);
		expect(press('c')).toBe(false);
	});

	it('says that there is no connection, and can be tried again', async () => {
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
		const { ctx, press } = setup();
		const { load, fail } = slow();
		fail();
		expect(await loadDialog(ctx, load)).toBeUndefined();
		const message = 'The dialog could not be loaded. Check your connection.';
		expect(ctx.toasts).toEqual([{ message, kind: 'error' }]);
		expect(warn).toHaveBeenCalledOnce();
		expect(press('a')).toBe(false);
		expect(await loadDialog(ctx, async () => 'here')).toBe('here');
		expect(STRINGS.en[message]).toBe(message);
		const german = await loadEditorStrings('de');
		expect(german[message]).toMatch(/Verbindung/);
	});
});
