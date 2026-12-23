// @vitest-environment jsdom
import { createVsdx } from 'ooxml-core/visio';
import { afterEach, expect, it, vi } from 'vitest';
import { setupFormattingViewer } from './__fixtures__/formatting-viewer';
import { ORG_COLUMNS_STRINGS } from './locales/org-chart-columns';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const FRENCH = 'Nom,Poste,Responsable\nAda,PDG,\nBo,DAF,Ada\n';

async function setup(csv: string) {
	const view = await setupFormattingViewer();
	await view.controller.load(await createVsdx({ width: 11, height: 8.5 }));
	view.edits.length = 0;
	view.commands.run({ type: 'org-chart', command: 'import' });
	const input = await vi.waitFor(() => {
		const found = view.root.querySelector<HTMLInputElement>('[data-import-org]');
		expect(found).toBeTruthy();
		return found!;
	});
	Object.defineProperty(input, 'files', {
		configurable: true,
		value: [new File([csv], 'people.csv', { type: 'text/csv' })],
	});
	input.dispatchEvent(new Event('change'));
	const dialog = () => view.root.querySelector<HTMLElement>('.org-columns-dialog');
	return {
		...view,
		dialog,
		opened: () => vi.waitFor(() => expect(dialog()).toBeTruthy()),
		column: (part: string) =>
			view.root.querySelector<HTMLSelectElement>(`[name="org-column-${part}"]`)!,
		button: (name: string) =>
			view.root
				.querySelector(`[command="org-columns-dialog-${name}"]`)!
				.dispatchEvent(new CustomEvent('office-command')),
		names: () =>
			view.controller.state
				.document!.pages[0]!.shapes.map((shape) => shape.text.plainText)
				.filter(Boolean),
	};
}

it('imports known headings without asking', async () => {
	const view = await setup('Name,Title,Reports To\nAda,CEO,\nBo,CFO,Ada\n');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Imported the org chart.'));
	expect(view.dialog()).toBeNull();
	expect(view.names()).toEqual(['Ada\nCEO', 'Bo\nCFO']);
	view.dispose();
});

it('asks which columns to use when the headings are not known', async () => {
	const view = await setup(FRENCH);
	await view.opened();
	const alert = () => view.dialog()!.querySelector('[role="alert"]')!.textContent;
	expect([...view.column('name').options].map((option) => option.textContent)).toEqual([
		'(choose a column)',
		'Nom',
		'Poste',
		'Responsable',
	]);
	view.button('ok');
	expect(alert()).toBe('Choose the column with the names.');
	view.column('name').value = '0';
	view.column('reportsTo').value = '0';
	view.button('ok');
	expect(alert()).toBe('Name and Reports To need different columns.');
	expect(view.edits).toEqual([]);
	view.column('reportsTo').value = '2';
	view.button('ok');
	await vi.waitFor(() => expect(view.feedback.at(-1)).toBe('Imported the org chart.'));
	expect(view.dialog()).toBeNull();
	expect(view.names()).toEqual(['Ada', 'Bo']);
	expect(view.edits).toHaveLength(1);
	view.dispose();
});

it('imports nothing after Cancel or when another drawing opens meanwhile', async () => {
	const cancelled = await setup(FRENCH);
	await cancelled.opened();
	cancelled.button('cancel');
	await vi.waitFor(() => expect(cancelled.feedback.at(-1)).toBe('No changes were made.'));
	expect(cancelled.dialog()).toBeNull();
	expect(cancelled.edits).toEqual([]);
	cancelled.dispose();

	const replaced = await setup(FRENCH);
	await replaced.opened();
	await replaced.controller.load(await createVsdx({ width: 5, height: 5 }));
	await vi.waitFor(() => expect(replaced.dialog()).toBeNull());
	expect(replaced.edits).toEqual([]);
	replaced.dispose();
});

it('has its wording in every language', () => {
	const keys = Object.keys(ORG_COLUMNS_STRINGS.de).sort();
	for (const [locale, strings] of Object.entries(ORG_COLUMNS_STRINGS)) {
		expect(Object.keys(strings).sort(), locale).toEqual(keys);
		expect(
			Object.values(strings).every((text) => text.trim()),
			locale,
		).toBe(true);
	}
});
