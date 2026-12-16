// @vitest-environment jsdom
import { afterEach, beforeAll, expect, it } from 'vitest';
import { loadMailMergeStationery, type LabelOptions } from 'ooxml-core/docx/mail-merge';
import { must } from '../test-support';
import type { MailingsDialog } from './dialog';
import { CUSTOM_LABELS_KEY } from './label-store';
import { labelsDialog } from './labels-dialog';
import { mailingsText } from './strings';

let engine: Awaited<ReturnType<typeof loadMailMergeStationery>>;
beforeAll(async () => {
	engine = await loadMailMergeStationery();
}, 60_000);
afterEach(() => {
	document.body.replaceChildren();
	localStorage.removeItem(CUSTOM_LABELS_KEY);
});

function fakeDialog(): MailingsDialog {
	const element = document.createElement('div');
	const content = document.createElement('div');
	element.append(content);
	document.body.append(element);
	return {
		element,
		content,
		t: (label) => mailingsText('en', label),
		close: () => element.remove(),
		onClose: () => undefined,
		actions: (...buttons) => {
			const cancel = document.createElement('button');
			cancel.textContent = buttons.length ? 'Cancel' : 'Close';
			cancel.addEventListener('click', () => element.remove());
			element.append(cancel, ...buttons);
		},
		show: () => undefined,
	};
}

function open() {
	const applied: LabelOptions[] = [];
	const dialogs: MailingsDialog[] = [];
	const main = fakeDialog();
	labelsDialog(main, engine, false, (options) => applied.push(options), {
		locale: 'en',
		nested: (_title, build) => {
			const nested = fakeDialog();
			dialogs.push(nested);
			build(nested);
		},
	});
	const button = (scope: ParentNode, text: string) =>
		must([...scope.querySelectorAll('button')].find((item) => item.textContent === text));
	const field = <T extends HTMLElement>(scope: ParentNode, label: string) =>
		must(scope.querySelector<T>(`[aria-label="${label}"]`));
	const type = (input: HTMLInputElement, value: string) => {
		input.value = value;
		input.dispatchEvent(new Event('input'));
	};
	return { main, applied, dialogs, button, field, type };
}

it('makes a custom label with New Label, refusing a sheet larger than the page', () => {
	const { main, applied, dialogs, button, field, type } = open();
	expect(field<HTMLSelectElement>(main.element, 'Product number').value).toBe('5160');
	button(main.element, 'New Label...').click();
	const details = must(dialogs[0]).element;
	const ok = button(details, 'OK');
	const issue = must(details.querySelector('[role="alert"]'));
	expect(ok.disabled).toBe(true);
	expect(issue.textContent).toBe('Type a label name.');
	// New Label starts from the selected product: 5160 is 3 across 2.63 in labels at 2.75 in.
	expect(field<HTMLInputElement>(details, 'Label width (in)').value).toBe('2.63');
	expect(field<HTMLInputElement>(details, 'Horizontal pitch (in)').value).toBe('2.75');
	expect(field<HTMLSelectElement>(details, 'Page size').value).toBe('letter');
	expect(details.querySelector('svg')?.textContent).toContain('Top margin');
	type(field(details, 'Label name'), 'Shelf tags');
	expect(ok.disabled).toBe(false);
	type(field(details, 'Number across'), '4');
	expect(ok.disabled).toBe(true);
	expect(issue.textContent).toBe(
		'The margins, label size and number across or down values produce a page that is larger than the label page size.',
	);
	type(field(details, 'Number across'), '2');
	type(field(details, 'Horizontal pitch (in)'), '2');
	expect(issue.textContent).toBe(
		'The horizontal pitch must be at least the label width, and the vertical pitch at least the label height.',
	);
	type(field(details, 'Horizontal pitch (in)'), '4');
	field<HTMLSelectElement>(details, 'Page size').value = 'a4';
	field<HTMLSelectElement>(details, 'Page size').dispatchEvent(new Event('change'));
	expect(field<HTMLInputElement>(details, 'Page width (in)').value).toBe('8.27');
	expect(ok.disabled).toBe(false);
	ok.click();
	expect(details.isConnected).toBe(false);
	expect(field<HTMLSelectElement>(main.element, 'Label vendor').value).toBe('Custom');
	expect(field<HTMLSelectElement>(main.element, 'Product number').value).toBe('Shelf tags');
	const stored = JSON.parse(must(localStorage.getItem(CUSTOM_LABELS_KEY)));
	expect(stored).toEqual([
		expect.objectContaining({ product: 'Shelf tags', columns: 2, rows: 10, pageWidth: 11_906 }),
	]);
	button(main.element, 'New Document').click();
	expect(applied[0]).toMatchObject({
		product: 'Shelf tags',
		vendor: 'Custom',
		spec: { columns: 2, width: 3780, gap: 1980 },
	});
	expect(engine.createLabels(must(applied[0])).sections?.[0]?.pageWidthTwips).toBe(11_906);
});

it('shows a catalogue product read-only, edits a custom one in place and deletes it', () => {
	const { main, dialogs, button, field, type } = open();
	button(main.element, 'Details...').click();
	const catalogue = must(dialogs[0]).element;
	expect(field<HTMLInputElement>(catalogue, 'Label width (in)').disabled).toBe(true);
	expect(catalogue.textContent).toContain('Catalogue labels cannot be changed.');
	expect([...catalogue.querySelectorAll('button')].map((b) => b.textContent)).toEqual(['Close']);
	button(catalogue, 'Close').click();

	button(main.element, 'New Label...').click();
	type(field(must(dialogs[1]).element, 'Label name'), 'Tags');
	button(must(dialogs[1]).element, 'OK').click();
	button(main.element, 'New Label...').click();
	const duplicate = must(dialogs[2]).element;
	type(field(duplicate, 'Label name'), 'TAGS');
	expect(duplicate.querySelector('[role="alert"]')?.textContent).toBe(
		'A custom label with this name already exists.',
	);
	button(duplicate, 'Cancel').click();

	button(main.element, 'Details...').click();
	const edit = must(dialogs[3]).element;
	expect(field<HTMLInputElement>(edit, 'Label name').value).toBe('Tags');
	type(field(edit, 'Number down'), '5');
	button(edit, 'OK').click();
	const stored = JSON.parse(must(localStorage.getItem(CUSTOM_LABELS_KEY)));
	expect(stored).toHaveLength(1);
	expect(stored[0]).toMatchObject({ product: 'Tags', rows: 5 });

	const remove = button(main.element, 'Delete label');
	expect(remove.disabled).toBe(false);
	remove.click();
	expect(JSON.parse(must(localStorage.getItem(CUSTOM_LABELS_KEY)))).toEqual([]);
	expect(field<HTMLSelectElement>(main.element, 'Product number').textContent).toContain(
		'No matching products',
	);
	expect(button(main.element, 'Details...').disabled).toBe(true);
});

it('measures in centimetres outside English', () => {
	const main = fakeDialog();
	const dialogs: MailingsDialog[] = [];
	labelsDialog(main, engine, true, () => undefined, {
		locale: 'fr',
		nested: (_title, build) => {
			const nested = fakeDialog();
			dialogs.push(nested);
			build(nested);
		},
	});
	must(
		[...main.element.querySelectorAll('button')].find((b) => b.textContent === 'Details...'),
	).click();
	expect(must(dialogs[0]).element.querySelector('[aria-label="Label width (cm)"]')).not.toBeNull();
});
