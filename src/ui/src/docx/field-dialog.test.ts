// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { InsertPartsHost } from './insert-parts-dialogs';
import { createFieldDialog } from './insert-parts-more-dialogs';

afterEach(() => document.body.replaceChildren());

function dialogWith(inserted: [string, string][]) {
	const host = {
		editable: () => true,
		focus: () => {},
		properties: () => ({ core: { creator: 'Ada', title: 'Report' }, app: {}, custom: [] }),
		insertField: (instr: string, result: string) => inserted.push([instr, result]),
	} as unknown as InsertPartsHost;
	const dialog = createFieldDialog(host);
	document.body.append(dialog.element);
	dialog.open();
	const select = (selector: string) => dialog.element.querySelector(selector)!;
	return { dialog, select };
}

describe('Insert > Quick Parts > Field', () => {
	it('lists the fields an update computes, with their codes, and inserts what the code box says', () => {
		const inserted: [string, string][] = [];
		const { dialog, select } = dialogWith(inserted);
		const names = select('select[size]') as HTMLSelectElement;
		const enabled = [...names.options].filter((option) => !option.disabled).map((o) => o.value);
		expect(enabled).toEqual(
			expect.arrayContaining(['PAGE', 'NUMPAGES', 'DATE', 'TIME', '=', 'IF']),
		);
		expect([...names.options].filter((option) => option.disabled).map((o) => o.value)).toEqual([
			'DDE',
			'IncludePicture',
			'IncludeText',
			'Link',
		]);
		names.value = 'DATE';
		names.dispatchEvent(new Event('change'));
		const code = [...dialog.element.querySelectorAll('input')].find(
			(input) => input.type !== 'checkbox',
		)!;
		expect(code.value).toBe('DATE \\@ "M/d/yyyy"');
		code.value = 'DATE \\@ "yyyy"';
		code.dispatchEvent(new Event('input'));
		(
			[...dialog.element.querySelectorAll('button')].find(
				(button) => button.textContent === 'OK',
			) as HTMLButtonElement
		).click();
		expect(inserted).toEqual([[' DATE \\@ "yyyy" \\* MERGEFORMAT ', ' ']]);
	});

	it('inserts a document property field with its value, without MERGEFORMAT when unchecked', () => {
		const inserted: [string, string][] = [];
		const { dialog, select } = dialogWith(inserted);
		const names = select('select[size]') as HTMLSelectElement;
		names.value = 'AUTHOR';
		names.dispatchEvent(new Event('change'));
		const box = dialog.element.querySelector('input[type="checkbox"]') as HTMLInputElement;
		box.checked = false;
		(
			[...dialog.element.querySelectorAll('button')].find(
				(button) => button.textContent === 'OK',
			) as HTMLButtonElement
		).click();
		expect(inserted).toEqual([[' AUTHOR ', 'Ada']]);
	});
});
