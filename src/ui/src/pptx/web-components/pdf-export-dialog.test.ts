// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { loadOnDemand } from '../on-demand-loader';
import { choosePdfExportSelection, registerPptxWebControls } from './index';
import type { PptxUiPdfExportDialogElement } from './index';
import type { PptxUiSelectElement } from './select-value';

beforeAll(async () => {
	registerPptxWebControls();
	await loadOnDemand();
}, 120_000);
afterEach(() => document.body.replaceChildren());

type Shadowed = HTMLElement & { shadowRoot: ShadowRoot };
type Checkable = HTMLElement & { checked: boolean };

function dialog(): PptxUiPdfExportDialogElement {
	const host = document.createElement('pptx-ui-pdf-export-dialog') as PptxUiPdfExportDialogElement;
	host.slides = [{}, { hidden: true }, {}, {}];
	host.currentSlide = 2;
	document.body.append(host);
	return host;
}

const footerButton = (host: HTMLElement, id: string) =>
	(
		host.querySelector('office-ui-dialog-footer') as Shadowed
	).shadowRoot.querySelector<HTMLButtonElement>(`button[data-action="${id}"]`)!;
const byTestId = <T extends HTMLElement>(host: HTMLElement, id: string) =>
	host.querySelector<T>(`[data-testid="${id}"]`)!;
const pick = (host: HTMLElement, range: string) =>
	byTestId<Checkable>(host, `pptx-pdf-export-range-${range}`).click();

describe('pptx-ui-pdf-export-dialog', () => {
	it('opens on All with the hidden-slide setting, translated', () => {
		const host = dialog();
		host.includeHiddenSlides = true;
		host.translateLabel = (key) => (key === 'pptx.pdfExport.dialog.title' ? 'PDF-Optionen' : key);
		host.open = true;
		const shell = host.querySelector('office-ui-dialog') as HTMLElement & {
			open: boolean;
			heading: string;
		};
		expect(shell.open).toBe(true);
		expect(shell.heading).toBe('PDF-Optionen');
		expect(byTestId<Checkable>(host, 'pptx-pdf-export-range-all').checked).toBe(true);
		expect(byTestId<Checkable>(host, 'pptx-pdf-export-include-hidden').checked).toBe(true);
		expect(byTestId<HTMLInputElement>(host, 'pptx-pdf-export-from').disabled).toBe(true);
		expect(byTestId<HTMLInputElement>(host, 'pptx-pdf-export-to').value).toBe('4');
	});

	it('confirms the current slide as an explicit selection and closes', () => {
		const host = dialog();
		host.open = true;
		const confirmed = vi.fn();
		const closed = vi.fn();
		host.addEventListener('pdf-export-confirm', (event) =>
			confirmed((event as CustomEvent).detail),
		);
		host.addEventListener('dialog-close', closed);
		pick(host, 'current');
		footerButton(host, 'insert').click();
		expect(confirmed).toHaveBeenCalledExactlyOnceWith({
			choice: { range: 'current', from: 1, to: 4, includeHiddenSlides: false },
			selection: { slideIndexes: [2], includeHiddenSlides: true },
		});
		expect(host.open).toBe(false);
		expect(closed).toHaveBeenCalledOnce();
	});

	it('disables Export and explains an invalid range, then confirms a valid one', () => {
		const host = dialog();
		host.open = true;
		const confirmed = vi.fn();
		host.addEventListener('pdf-export-confirm', (event) =>
			confirmed((event as CustomEvent).detail),
		);
		pick(host, 'slides');
		const from = byTestId<HTMLInputElement>(host, 'pptx-pdf-export-from');
		const to = byTestId<HTMLInputElement>(host, 'pptx-pdf-export-to');
		expect(from.disabled).toBe(false);
		from.value = '3';
		to.value = '9';
		to.dispatchEvent(new Event('input'));
		expect(footerButton(host, 'insert').disabled).toBe(true);
		expect(byTestId(host, 'pptx-pdf-export-error').textContent).toBe(
			'Enter slide numbers from 1 to 4.',
		);
		to.value = '4';
		to.dispatchEvent(new Event('input'));
		expect(byTestId(host, 'pptx-pdf-export-error').textContent).toBe('');
		to.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
		expect(confirmed).toHaveBeenCalledExactlyOnceWith(
			expect.objectContaining({ selection: { from: 3, to: 4, includeHiddenSlides: false } }),
		);
	});

	it('reports Cancel without confirming', () => {
		const host = dialog();
		host.open = true;
		const confirmed = vi.fn();
		const closed = vi.fn();
		host.addEventListener('pdf-export-confirm', confirmed);
		host.addEventListener('dialog-close', closed);
		footerButton(host, 'cancel').click();
		return Promise.resolve().then(() => {
			expect(confirmed).not.toHaveBeenCalled();
			expect(closed).toHaveBeenCalledOnce();
			expect(host.open).toBe(false);
		});
	});
});

describe('pptx-ui-pdf-export-dialog inputs', () => {
	it('takes slides and the hidden-slide setting set after open', () => {
		const host = document.createElement(
			'pptx-ui-pdf-export-dialog',
		) as PptxUiPdfExportDialogElement;
		document.body.append(host);
		host.open = true;
		host.slides = [{}, {}, {}];
		host.includeHiddenSlides = true;
		expect(byTestId<HTMLInputElement>(host, 'pptx-pdf-export-to').value).toBe('3');
		expect(byTestId<Checkable>(host, 'pptx-pdf-export-include-hidden').checked).toBe(true);
		// Once the user changed something, a later input no longer resets the choice.
		pick(host, 'current');
		host.slides = [{}, {}, {}, {}];
		expect(byTestId<Checkable>(host, 'pptx-pdf-export-range-current').checked).toBe(true);
	});
});

describe('choosePdfExportSelection', () => {
	const settings = { mode: 'vector' as const, includeHiddenSlides: false };

	it('mounts the dialog in the container and resolves to the confirmed selection', async () => {
		const container = document.createElement('div');
		document.body.append(container);
		const chosen = choosePdfExportSelection(container, {
			settings,
			slides: [{}, {}],
			currentSlide: 1,
		});
		const host = container.querySelector('pptx-ui-pdf-export-dialog') as HTMLElement;
		expect(host).not.toBeNull();
		pick(host, 'current');
		footerButton(host, 'insert').click();
		await expect(chosen).resolves.toEqual({ slideIndexes: [1], includeHiddenSlides: true });
		expect(container.querySelector('pptx-ui-pdf-export-dialog')).toBeNull();
	});

	it('resolves to null on Cancel', async () => {
		const container = document.createElement('div');
		document.body.append(container);
		const chosen = choosePdfExportSelection(container, { settings, slides: [{}], currentSlide: 0 });
		footerButton(container.querySelector('pptx-ui-pdf-export-dialog')!, 'cancel').click();
		await expect(chosen).resolves.toBeNull();
	});

	it('asks for the range for the picture export too and marks it as pictures', async () => {
		const container = document.createElement('div');
		document.body.append(container);
		const chosen = choosePdfExportSelection(container, {
			settings: { mode: 'pictures', includeHiddenSlides: false },
			slides: [{}, {}],
			currentSlide: 1,
		});
		const host = container.querySelector('pptx-ui-pdf-export-dialog') as HTMLElement;
		expect(host).not.toBeNull();
		pick(host, 'current');
		footerButton(host, 'insert').click();
		await expect(chosen).resolves.toEqual({
			slideIndexes: [1],
			includeHiddenSlides: true,
			publication: { pictures: true },
		});
		expect(container.childElementCount).toBe(0);
	});

	it('asks nothing without a container to mount the dialog in', async () => {
		await expect(
			choosePdfExportSelection(undefined, {
				settings: { mode: 'pictures', includeHiddenSlides: false },
				slides: [{}],
				currentSlide: 0,
			}),
		).resolves.toEqual({});
	});
});

it('exports the slides ticked in the selection list, a shared checkbox per slide', () => {
	const host = dialog();
	host.sources = { selected: [0, 2] };
	host.open = true;
	const confirmed = vi.fn();
	host.addEventListener('pdf-export-confirm', (event) => confirmed((event as CustomEvent).detail));
	pick(host, 'selection');
	const list = byTestId<HTMLElement>(host, 'pptx-pdf-export-selection');
	expect(list.hidden).toBe(false);
	expect(list.querySelector('select')).toBeNull();
	const boxes = [...list.querySelectorAll<Checkable>('pptx-ui-checkbox')];
	expect(boxes.map((box) => box.checked)).toStrictEqual([true, false, true, false]);
	boxes[0]!.click();
	boxes[3]!.click();
	footerButton(host, 'insert').click();
	expect(confirmed).toHaveBeenCalledExactlyOnceWith(
		expect.objectContaining({ selection: { slideIndexes: [2, 3], includeHiddenSlides: false } }),
	);
});

it('offers the named show and keeps ordered repetitions while excluding hidden members', async () => {
	const host = dialog();
	Object.assign(host, {
		customShows: [{ id: '0', name: 'Inert custom sequence', slideIndexes: [3, 1, 0, 3] }],
	});
	host.includeHiddenSlides = true;
	host.open = true;
	const confirmed = vi.fn();
	host.addEventListener('pdf-export-confirm', (event) => confirmed((event as CustomEvent).detail));
	pick(host, 'customShow');
	const shows = byTestId<PptxUiSelectElement>(host, 'pptx-pdf-export-custom-show');
	expect(shows.options[0]?.textContent).toBe('Inert custom sequence');
	expect(shows.value).toBe('0');
	footerButton(host, 'insert').click();
	expect(confirmed).toHaveBeenCalledExactlyOnceWith(
		expect.objectContaining({
			selection: { orderedSlideIndexes: [3, 1, 0, 3], includeHiddenSlides: false },
		}),
	);
});
