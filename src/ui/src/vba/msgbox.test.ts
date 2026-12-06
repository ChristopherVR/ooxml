import { afterEach, describe, expect, it } from 'vitest';
import { VbMsgBoxStyle as S } from './msgbox-style';
import { askVbaInputBox, showVbaInputBox, showVbaMsgBox } from './vba-dialogs';

afterEach(() => document.body.replaceChildren());

const box = (tag = 'office-ui-vba-msgbox') => document.querySelector(tag) as HTMLElement;
const root = (tag?: string) => box(tag).shadowRoot as ShadowRoot;
const buttons = () => [...root().querySelectorAll<HTMLButtonElement>('.actions button')];
const key = (el: Element, k: string, init: KeyboardEventInit = {}) =>
	el.dispatchEvent(
		new KeyboardEvent('keydown', {
			key: k,
			bubbles: true,
			composed: true,
			cancelable: true,
			...init,
		}),
	);
const tick = () => new Promise((resolve) => setTimeout(resolve, 0));

describe('showVbaMsgBox', () => {
	it('shows the button set, title and prompt, and returns the chosen value', async () => {
		const answer = showVbaMsgBox(null, {
			prompt: 'Save?',
			title: 'Book1',
			buttons: S.vbYesNoCancel + S.vbQuestion,
		});
		expect(buttons().map((b) => b.textContent)).toEqual(['Yes', 'No', 'Cancel']);
		expect(root().querySelector('h2')?.textContent).toBe('Book1');
		expect(root().querySelector('.message')?.textContent).toBe('Save?');
		const dialog = root().querySelector('.box')!;
		expect(dialog.getAttribute('role')).toBe('alertdialog');
		const described = root().getElementById(dialog.getAttribute('aria-describedby')!)!;
		expect(described.querySelector('[role="img"]')?.getAttribute('aria-label')).toBe('Question');
		buttons()[1]!.click();
		expect(await answer).toBe(7);
		expect(document.querySelector('office-ui-vba-msgbox')).toBeNull();
	});

	for (const [style, index, value] of [
		[S.vbOKOnly, 0, 1],
		[S.vbOKCancel, 1, 2],
		[S.vbAbortRetryIgnore, 0, 3],
		[S.vbAbortRetryIgnore, 1, 4],
		[S.vbAbortRetryIgnore, 2, 5],
		[S.vbYesNo, 0, 6],
		[S.vbRetryCancel, 0, 4],
	] as const)
		it(`returns ${value} for button ${index} of style ${style}`, async () => {
			const answer = showVbaMsgBox(null, { prompt: 'p', buttons: style });
			buttons()[index]!.click();
			expect(await answer).toBe(value);
		});

	it('focuses the default button and answers Enter with it', async () => {
		const answer = showVbaMsgBox(null, {
			prompt: 'p',
			buttons: S.vbYesNoCancel + S.vbDefaultButton2,
		});
		await tick();
		expect(root().activeElement?.textContent).toBe('No');
		expect(buttons()[1]!.classList.contains('default')).toBe(true);
		key(root().querySelector('.box')!, 'Enter');
		expect(await answer).toBe(7);
	});

	it('answers Escape with Cancel or OK, and ignores it for Yes/No', async () => {
		const cancel = showVbaMsgBox(null, { prompt: 'p', buttons: S.vbOKCancel });
		key(box(), 'Escape');
		expect(await cancel).toBe(2);
		const ok = showVbaMsgBox(null, { prompt: 'p' });
		key(box(), 'Escape');
		expect(await ok).toBe(1);
		const yesNo = showVbaMsgBox(null, { prompt: 'p', buttons: S.vbYesNo });
		key(box(), 'Escape');
		(root().querySelector('.box') as HTMLElement).click();
		await tick();
		expect(box()).not.toBeNull();
		buttons()[0]!.click();
		expect(await yesNo).toBe(6);
	});

	it('captions the buttons in the locale and defaults the title', async () => {
		const answer = showVbaMsgBox(null, {
			prompt: 'p',
			buttons: S.vbYesNo + S.vbCritical,
			locale: 'de-DE',
		});
		expect(buttons().map((b) => b.textContent)).toEqual(['Ja', 'Nein']);
		expect(root().querySelector('h2')?.textContent).toBe('Visual Basic');
		expect(root().querySelector('[role="img"]')?.getAttribute('aria-label')).toBe('Fehler');
		buttons()[0]!.click();
		await answer;
	});

	it('resolves 0 when the box is removed unanswered, and queues boxes in order', async () => {
		const first = showVbaMsgBox(null, { prompt: 'one' });
		const second = showVbaMsgBox(null, { prompt: 'two', buttons: S.vbOKCancel });
		expect(document.querySelectorAll('office-ui-vba-msgbox')).toHaveLength(1);
		box().remove();
		expect(await first).toBe(0);
		await tick();
		expect(root().querySelector('.message')?.textContent).toBe('two');
		buttons()[1]!.click();
		expect(await second).toBe(2);
	});

	it('reads right-to-left and end-aligned when asked', async () => {
		const answer = showVbaMsgBox(null, {
			prompt: 'p',
			buttons: S.vbMsgBoxRtlReading + S.vbMsgBoxRight,
		});
		const row = root().querySelector('.message-row')!;
		expect(row.getAttribute('dir')).toBe('rtl');
		expect(row.classList.contains('end')).toBe(true);
		buttons()[0]!.click();
		await answer;
	});
});

describe('showVbaInputBox', () => {
	const input = () => root('office-ui-vba-inputbox').querySelector('input') as HTMLInputElement;
	const button = (cls: string) =>
		root('office-ui-vba-inputbox').querySelector(`button.${cls}`) as HTMLButtonElement;

	it('returns the typed text on OK and "" on Cancel', async () => {
		const typed = showVbaInputBox(null, {
			prompt: 'Your name?',
			title: 'Ask',
			defaultValue: 'Ann',
		});
		expect(input().value).toBe('Ann');
		expect(root('office-ui-vba-inputbox').querySelector('h2')?.textContent).toBe('Ask');
		input().value = 'Bob';
		button('confirm').click();
		expect(await typed).toBe('Bob');
		const cancelled = showVbaInputBox(null, { prompt: 'p', defaultValue: 'x' });
		button('cancel').click();
		expect(await cancelled).toBe('');
	});

	it('puts OK before Cancel, as VBA does', async () => {
		const asked = showVbaInputBox(null, { prompt: 'p' });
		const buttons = [...root('office-ui-vba-inputbox').querySelectorAll('.actions button')];
		expect(buttons.map((item) => item.className.split(' ')[0])).toEqual(['confirm', 'cancel']);
		button('cancel').click();
		await asked;
	});

	it('tells Cancel from an empty answer and translates its buttons', async () => {
		const empty = askVbaInputBox(null, { prompt: 'p', locale: 'fr' });
		expect(button('confirm').textContent).toBe('OK');
		expect(button('cancel').textContent).toBe('Annuler');
		key(input(), 'Enter');
		expect(await empty).toEqual({ cancelled: false, value: '' });
		const escaped = askVbaInputBox(null, { prompt: 'p' });
		key(input(), 'Escape');
		expect(await escaped).toEqual({ cancelled: true, value: '' });
	});
});
