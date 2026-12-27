// @vitest-environment jsdom
import { createOfficeObject } from 'ooxml-core/office-object';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { OfficeDialogFooterState } from '../dialog/dialog-footer';
import { fittedObjectSize, pickOfficeObject } from './index';

// No test DOM decodes an SVG or draws on a canvas: the picture is the SVG itself.
vi.mock('../picture-svg', () => ({
	rasterizeSvg: async (svg: Uint8Array) => ({ png: svg, width: 1, height: 1 }),
}));

let host: HTMLElement;
beforeEach(() => {
	host = document.body.appendChild(document.createElement('div'));
});
afterEach(() => document.body.replaceChildren());

type Footer = HTMLElement & { state: OfficeDialogFooterState };

function open(options?: Parameters<typeof pickOfficeObject>[1]) {
	const result = pickOfficeObject(host, options);
	const find = <T extends HTMLElement>(selector: string) => host.querySelector<T>(selector)!;
	const footer = find<Footer>('office-ui-dialog-footer');
	const tabs = [...host.querySelectorAll<HTMLButtonElement>('[role=tab]')];
	const input = find<HTMLInputElement>('input[type=file]');
	return {
		result,
		tabs,
		types: find<HTMLSelectElement>('select'),
		icon: find<HTMLInputElement>('input[type=checkbox]'),
		selected: () => tabs.filter((tab) => tab.getAttribute('aria-selected') === 'true'),
		panels: () =>
			[...host.querySelectorAll<HTMLElement>('[role=tabpanel]')].filter((panel) => !panel.hidden),
		text: (role: string) => find(`.office-insert-object [role=${role}]`).textContent,
		canInsert: () => !footer.state.actions.find(({ id }) => id === 'insert')!.disabled,
		press: (id: string) =>
			footer.dispatchEvent(new CustomEvent('office-dialog-footer-request', { detail: { id } })),
		choose(name: string, bytes: Uint8Array) {
			Object.defineProperty(input, 'files', {
				configurable: true,
				value: [new File([bytes.slice()], name)],
			});
			input.dispatchEvent(new Event('change'));
		},
	};
}

it('lists what this package can create, and opens on Create New', () => {
	const dialog = open({ locale: 'en' });
	expect([...dialog.types.options].map(({ text, value }) => [text, value])).toEqual([
		['Excel Worksheet', 'xlsx'],
		['PowerPoint Presentation', 'pptx'],
		['Word Document', 'docx'],
		['Visio Drawing', 'vsdx'],
	]);
	expect(dialog.selected().map((tab) => tab.textContent)).toEqual(['Create New']);
	expect(dialog.panels().map((panel) => panel.getAttribute('aria-labelledby'))).toEqual([
		dialog.tabs[0]!.id,
	]);
	expect(dialog.canInsert()).toBe(true);
	dialog.press('cancel');
});

it('creates the chosen object with the picture of its content', async () => {
	const dialog = open({ locale: 'en' });
	dialog.types.value = 'docx';
	dialog.press('insert');
	const picked = await dialog.result;
	expect(picked).toMatchObject({
		name: 'Word Document',
		created: true,
		format: { extension: 'docx', progId: 'Word.Document.12' },
		preview: { widthPx: 624, heightPx: 19, showContent: true },
	});
	await vi.waitFor(() => expect(host.querySelector('office-ui-dialog')).toBeNull());
});

it('shows a new object as an icon with its name when asked to', async () => {
	const dialog = open({ locale: 'en' });
	dialog.icon.click();
	dialog.press('insert');
	const { preview } = (await dialog.result)!;
	expect(preview).toMatchObject({ widthPx: 100, heightPx: 65, showContent: false });
	expect(new TextDecoder().decode(preview.png)).toContain('>Excel Worksheet</text>');
});

it('inserts a chosen file under its own name, and refuses one that is no Office file', async () => {
	const dialog = open({ locale: 'en' });
	dialog.tabs[1]!.click();
	expect(dialog.selected().map((tab) => tab.textContent)).toEqual(['Create from File']);
	expect(dialog.canInsert()).toBe(false);
	dialog.choose('Bad.xlsx', Uint8Array.of(1, 2, 3));
	expect(dialog.text('status')).toBe('Bad.xlsx');
	expect(dialog.canInsert()).toBe(true);
	dialog.press('insert');
	await vi.waitFor(() =>
		expect(dialog.text('alert')).toBe(
			'Choose a valid Word, Excel, PowerPoint or Visio file without macros, up to 32 MB.',
		),
	);
	const bytes = await createOfficeObject('xlsx');
	dialog.choose('Budget.xlsx', bytes);
	expect(dialog.text('alert')).toBe('');
	dialog.press('insert');
	const picked = await dialog.result;
	expect(picked).toMatchObject({ name: 'Budget.xlsx', created: false });
	expect(picked?.bytes).toEqual(bytes);
});

it('moves between its pages with the arrow keys, Home and End', () => {
	const dialog = open({ locale: 'en' });
	const press = (key: string) => {
		const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true });
		dialog.selected()[0]!.dispatchEvent(event);
		return [dialog.selected()[0]!.textContent, event.defaultPrevented];
	};
	expect(press('ArrowRight')).toEqual(['Create from File', true]);
	expect(press('ArrowRight')).toEqual(['Create New', true]);
	expect(press('End')).toEqual(['Create from File', true]);
	expect(press('Home')).toEqual(['Create New', true]);
	expect(press('a')).toEqual(['Create New', false]);
	expect(dialog.tabs.map((tab) => tab.tabIndex)).toEqual([0, -1]);
	dialog.press('cancel');
});

it('resolves with nothing when it is cancelled', async () => {
	const dialog = open({ locale: 'en' });
	dialog.press('cancel');
	await expect(dialog.result).resolves.toBeUndefined();
});

it('fits a large object to its place and leaves a small one as it is', () => {
	expect(fittedObjectSize({ widthPx: 640, heightPx: 360 }, 320, 400)).toEqual({
		width: 320,
		height: 180,
	});
	expect(fittedObjectSize({ widthPx: 100, heightPx: 65 }, 320, 400)).toEqual({
		width: 100,
		height: 65,
	});
});
