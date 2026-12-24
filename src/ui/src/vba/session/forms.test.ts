import { readVbaProjectBin } from 'ooxml-core/vba';
import { afterEach, describe, expect, it } from 'vitest';
import {
	choiceStreams,
	formProject,
	rangeStreams,
} from '../../../../core/vba/test-support/form-workbook';
import { testVbaWorker } from '../__fixtures__/worker';
import { VBA_EDITOR_EVENTS } from '../editor/editor-base';
import { VBA_TRUST_EVENTS } from '../index';
import { VbaDocumentSession } from './index';

const sessions: VbaDocumentSession[] = [];
afterEach(() => {
	for (const session of sessions.splice(0)) session.dispose();
	document.body.replaceChildren();
});

/** Opens the form of a project; its macro writes to the caption, which `caption` reads. */
async function open(options: Parameters<typeof formProject>[0]) {
	const notices = document.createElement('div');
	document.body.append(notices);
	const session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Microsoft Excel',
		dialogs: document.body,
		notices,
		fileName: () => 'Book.xlsm',
		locale: () => 'en',
		readOnly: () => false,
		onChange: () => undefined,
		onNotice: () => undefined,
		startWorker: testVbaWorker,
	});
	sessions.push(session);
	await session.loadResult(async () =>
		readVbaProjectBin(formProject({ modal: true, ...options }), { host: 'excel' }),
	);
	notices
		.querySelector('office-ui-vba-trust-bar')!
		.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	const find = () => document.querySelector('office-ui-vba-user-form');
	expect(session.runAssignedMacro('ShowForm')).toBe(true);
	await expect.poll(find).not.toBeNull();
	const root = find()!.shadowRoot!;
	const get = <T extends HTMLElement>(selector: string) => {
		const found = root.querySelector<T>(selector);
		if (!found) throw new Error(`No ${selector}`);
		return found;
	};
	return { session, find, root, get, caption: () => root.querySelector('h2')?.textContent };
}

const key = (target: HTMLElement, name: string) =>
	target.dispatchEvent(
		new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true }),
	);
const change = (target: HTMLElement, type = 'change') =>
	target.dispatchEvent(new Event(type, { bubbles: true }));

describe('running forms with choices and ranges', () => {
	it('runs option groups, a toggle button, a list box and both kinds of combo box', async () => {
		const { get, root, caption } = await open({
			streams: choiceStreams,
			code: `Private Sub UserForm_Initialize()
Dim c As Object
For Each c In Me.Controls
If TypeName(c) = "ListBox" Or TypeName(c) = "ComboBox" Then c.List = Array("<b>Oslo</b>", "Bern", "Lima")
Next
End Sub
Private Sub Ship_Click()
Caption = "ship " & Pickup.Value
End Sub
Private Sub Express_Change()
Caption = "express " & Express.Value
End Sub
Private Sub Cities_Click()
Caption = Cities.ListIndex & " " & Cities.Value
End Sub
Private Sub Carriers_Change()
Caption = "carrier " & Carriers.Text
End Sub
Private Sub Country_Change()
Caption = "country " & Country.Text & Country.ListIndex
End Sub`,
		});
		const radios = [...root.querySelectorAll<HTMLInputElement>('input[type=radio]')];
		expect(radios.map((r) => [r.name, r.checked])).toEqual([
			['group-0', true],
			['group-0', false],
		]);
		radios[1]!.click();
		await expect.poll(caption).toBe('ship False');
		expect(radios.map((r) => r.checked)).toEqual([false, true]);

		const toggle = get<HTMLButtonElement>('button[aria-pressed]');
		expect(toggle.getAttribute('aria-pressed')).toBe('true');
		toggle.click();
		await expect.poll(caption).toBe('express False');
		expect(toggle.getAttribute('aria-pressed')).toBe('false');

		const list = get<HTMLSelectElement>('select[size]');
		expect(root.querySelector('b')).toBeNull();
		expect(list.selectedIndex).toBe(-1);
		expect(Array.from(list.options, (o) => o.text)).toEqual(['<b>Oslo</b>', 'Bern', 'Lima']);
		list.selectedIndex = 1;
		change(list);
		await expect.poll(caption).toBe('1 Bern');
		expect(list.selectedIndex).toBe(1);

		const drop = get<HTMLSelectElement>('select:not([size])');
		expect(drop.selectedIndex).toBe(0);
		drop.selectedIndex = 3;
		change(drop);
		await expect.poll(caption).toBe('carrier Lima');
		expect(drop.selectedIndex).toBe(3);

		const combo = get<HTMLInputElement>('input[list]');
		expect(combo.value).toBe('Australia');
		expect(root.getElementById(combo.getAttribute('list')!)?.childElementCount).toBe(3);
		combo.value = 'Bern';
		change(combo, 'input');
		await expect.poll(caption).toBe('country Bern1');
	});

	it('applies a second choice after rows were added, and drops it after they were replaced', async () => {
		const { get, root, caption } = await open({
			streams: choiceStreams,
			code: `Private Sub UserForm_Initialize()
Cities.MultiSelect = 1
Cities.List = Array("a", "b", "c")
End Sub
Private Sub Cities_Change()
Caption = Caption & Cities.ListCount & Cities.List(Cities.ListIndex) & " "
If Cities.ListCount = 3 Then
Cities.AddItem "d"
Else
Cities.List = Array("x", "y")
End If
End Sub`,
		});
		const click = (row: number) =>
			get('.rows').querySelectorAll<HTMLElement>('[role=option]')[row]!.click();
		const before = caption()!;
		for (const row of [0, 1, 2]) click(row);
		await expect
			.poll(() => Array.from(root.querySelectorAll('.rows > div'), (row) => row.textContent))
			.toEqual(['x', 'y']);
		await expect.poll(caption).toBe(`${before}3a 4b `);
		expect(root.querySelectorAll('[aria-selected=true]')).toHaveLength(0);
	});

	it('steps a spin button and scrolls from the keyboard, the pointer and a drag', async () => {
		const { root, caption } = await open({
			streams: rangeStreams,
			code: `Private count As Long
Private Sub HeightBox_SpinUp()
Caption = "up " & HeightBox.Value
End Sub
Private Sub HeightBox_SpinDown()
Caption = "down " & HeightBox.Value
End Sub
Private Sub Quantity_Scroll()
count = count + 1
End Sub
Private Sub Quantity_Change()
Caption = "at " & Quantity.Value & IIf(count > 0, " scrolled", "")
End Sub`,
		});
		const spin = root.querySelector<HTMLElement>('[role=spinbutton]')!;
		expect(spin.getAttribute('aria-valuenow')).toBe('9');
		expect([spin.getAttribute('aria-valuemin'), spin.getAttribute('aria-valuemax')]).toEqual([
			'-4',
			'44',
		]);
		key(spin, 'ArrowUp');
		await expect.poll(caption).toMatch(/^up /);
		await expect.poll(() => spin.getAttribute('aria-valuenow')).not.toBe('9');
		spin.querySelector<HTMLButtonElement>('button:last-child')!.click();
		await expect.poll(caption).toBe('down 9');

		// Min is 200 and Max 50, so the scroll box moves away from 200.
		const scroll = root.querySelector<HTMLInputElement>('input[type=range]')!;
		expect([scroll.value, scroll.max, scroll.getAttribute('aria-valuetext')]).toEqual([
			'56',
			'150',
			'144',
		]);
		key(scroll, 'PageDown');
		await expect.poll(caption).toBe('at 123');
		key(scroll, 'Home');
		await expect.poll(caption).toBe('at 200');
		// Min is at the top, so the scroll box is there.
		scroll.dispatchEvent(new MouseEvent('pointerdown', { clientX: 8, clientY: 8 }));
		for (const value of ['1', '2', '3', '4', '5']) {
			scroll.value = value;
			change(scroll, 'input');
		}
		change(scroll);
		await expect.poll(caption).toBe('at 195 scrolled');
		expect(scroll.value).toBe('5');
	});

	it('opens a form whose design holds a multi-line text box', async () => {
		const { get, caption } = await open({
			multiLine: true,
			code: `Private Sub UserForm_Initialize()
Entry.Text = "one" & vbCrLf & "two"
End Sub
Private Sub Entry_Change()
Caption = UBound(Split(Entry.Text, vbCrLf)) + 1 & " lines"
End Sub`,
		});
		const box = get<HTMLTextAreaElement>('textarea');
		expect(box.value).toBe('one\ntwo');
		box.value = 'one\ntwo\nthree';
		change(box, 'input');
		await expect.poll(caption).toBe('3 lines');
		expect(box.value).toBe('one\ntwo\nthree');
	});

	it('names fields by the label before them and follows SetFocus', async () => {
		const { root, get } = await open({
			code: `Private Sub UserForm_Initialize()
Confirmed.SetFocus
End Sub
Private Sub Confirmed_Click()
Submit.TabStop = False
Entry.SetFocus
End Sub`,
		});
		const field = get<HTMLInputElement>('input[type=text]');
		expect(field.getAttribute('aria-label')).toBe('Name');
		const check = get<HTMLInputElement>('input[type=checkbox]');
		await expect.poll(() => root.activeElement).toBe(check);
		check.click();
		await expect.poll(() => root.activeElement).toBe(field);
		expect(get('.body button').tabIndex).toBe(-1);
	});

	it.each([true, false])(
		'closes a form on Reset and starts it afresh (modal: %s)',
		async (modal) => {
			const { session, find } = await open({
				modal,
				streams: choiceStreams,
				code: `Private Sub UserForm_Initialize()
Cities.AddItem "Oslo"
End Sub`,
				main: `Sub ShowForm()
MainForm.Show
End Sub`,
			});
			const rows = () => find()?.shadowRoot!.querySelectorAll('select[size] option').length;
			await expect.poll(rows).toBe(1);
			session.openEditor('Module1');
			document
				.querySelector('office-ui-vba-editor')!
				.dispatchEvent(new CustomEvent(VBA_EDITOR_EVENTS.reset));
			await expect.poll(find).toBeNull();
			await expect.poll(() => session.runAssignedMacro('ShowForm')).toBe(true);
			await expect.poll(rows).toBe(1);
		},
	);

	it.each([true, false])(
		'closes a form on a Reset before its macro has ended (modal: %s)',
		async (modal) => {
			const { session, find } = await open({ modal, streams: choiceStreams, code: '' });
			session.openEditor('Module1');
			const editor = document.querySelector('office-ui-vba-editor')!;
			const reset = () => editor.dispatchEvent(new CustomEvent(VBA_EDITOR_EVENTS.reset));
			reset();
			await expect.poll(find).toBeNull();
			// The form appears while the Worker still runs the macro that shows it.
			const shown = new Promise<void>((resolve) => {
				const observer = new MutationObserver(() => {
					if (!find()) return;
					observer.disconnect();
					reset();
					resolve();
				});
				observer.observe(document.body, { childList: true });
			});
			await expect.poll(() => session.runAssignedMacro('ShowForm')).toBe(true);
			await shown;
			await expect.poll(find).toBeNull();
			await expect.poll(() => session.runAssignedMacro('ShowForm')).toBe(true);
			await expect.poll(find).not.toBeNull();
		},
	);

	it.each([true, false])('closes a form with its document (modal: %s)', async (modal) => {
		const design = { streams: choiceStreams, modal, code: '' };
		const replaced = await open(design);
		await replaced.session.loadResult(async () => ({ status: 'none' }));
		expect(replaced.find()).toBeNull();
		replaced.session.dispose();
		document.body.replaceChildren();
		const { session, find } = await open(design);
		session.dispose();
		expect(find()).toBeNull();
	});
});
