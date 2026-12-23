import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import type { OfficeGalleryState } from '../controls';
import { registerOfficeUi } from '../index';

beforeAll(() => registerOfficeUi());
afterEach(() => {
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

type Gallery = HTMLElement & { state: OfficeGalleryState | undefined; open: boolean };

const swatch =
	'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16"><rect width="16" height="16"/></svg>';
const STATE: OfficeGalleryState = {
	id: 'shading',
	label: 'Shading',
	sections: [
		{
			columns: 2,
			tileWidth: 16,
			tileHeight: 16,
			items: [{ id: 'red', label: 'Red', preview: swatch }],
		},
	],
	footer: [
		{ id: 'noFill', label: 'No Fill' },
		{ id: 'more', label: 'More Fill Colors...', input: 'color', value: '#336699' },
		{ id: 'dropper', label: 'Eyedropper', input: 'eyedropper' },
	],
};

function mount(state: OfficeGalleryState = STATE): Gallery {
	const gallery = document.createElement('office-ui-gallery') as Gallery;
	gallery.state = state;
	document.body.append(gallery);
	gallery.open = true;
	return gallery;
}

function picks(gallery: Gallery): unknown[] {
	const out: unknown[] = [];
	gallery.addEventListener('office-gallery-pick', (event) =>
		out.push((event as CustomEvent).detail),
	);
	return out;
}

const footer = (gallery: Gallery, id: string) =>
	gallery.querySelector<HTMLButtonElement>(`[data-gallery-footer="${id}"]`);

describe('office-ui-gallery footer commands that ask for a colour', () => {
	it('opens the colour dialog at the given colour and picks what it returns', () => {
		const gallery = mount();
		const out = picks(gallery);
		const input = gallery.querySelector<HTMLInputElement>('.footer-color-input')!;
		const click = vi.spyOn(input, 'click').mockImplementation(() => {});
		footer(gallery, 'more')!.click();
		expect(click).toHaveBeenCalledOnce();
		expect(input.value).toBe('#336699');
		// The popup closes while the dialog is up; the input stays to report the choice.
		expect(gallery.open).toBe(false);
		expect(out).toEqual([]);
		input.value = '#ABCDEF';
		input.dispatchEvent(new Event('change'));
		expect(out).toEqual([{ gallery: 'shading', itemId: 'more', action: '#abcdef' }]);
	});

	it('samples the page with the next press where the browser has no EyeDropper', async () => {
		const gallery = mount();
		const out = picks(gallery);
		const shape = document.createElement('div');
		shape.style.backgroundColor = 'rgb(68, 114, 196)';
		document.body.append(shape);
		vi.spyOn(document, 'elementFromPoint').mockReturnValue(shape);
		const reached = vi.fn();
		for (const type of ['pointerdown', 'click']) shape.addEventListener(type, reached);
		footer(gallery, 'dropper')!.click();
		expect(gallery.open).toBe(false);
		await vi.waitFor(() => expect(document.documentElement.style.cursor).toBe('crosshair'));
		const press = (type: string) =>
			shape.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true }));
		press('pointerdown');
		press('click');
		await vi.waitFor(() => expect(out).toHaveLength(1));
		expect(out).toEqual([{ gallery: 'shading', itemId: 'dropper', action: '#4472c4' }]);
		// The press only sampled: the page, and the selection in it, never saw it.
		expect(reached).not.toHaveBeenCalled();
		expect(document.documentElement.style.cursor).toBe('');
		press('click');
		expect(reached).toHaveBeenCalledOnce();
	});

	it('samples a colour with the EyeDropper and picks it', async () => {
		const open = vi.fn().mockResolvedValue({ sRGBHex: '#C00000' });
		vi.stubGlobal(
			'EyeDropper',
			class {
				open = open;
			},
		);
		const gallery = mount();
		const out = picks(gallery);
		footer(gallery, 'dropper')!.click();
		await vi.waitFor(() => expect(out).toHaveLength(1));
		expect(out).toEqual([{ gallery: 'shading', itemId: 'dropper', action: '#c00000' }]);
	});

	it('picks nothing when the sampling is cancelled', async () => {
		const open = vi.fn().mockRejectedValue(new DOMException('cancelled', 'AbortError'));
		vi.stubGlobal(
			'EyeDropper',
			class {
				open = open;
			},
		);
		const gallery = mount();
		const out = picks(gallery);
		footer(gallery, 'dropper')!.click();
		await vi.waitFor(() => expect(open).toHaveBeenCalled());
		await Promise.resolve();
		expect(out).toEqual([]);
	});

	it('has no colour input without a colour command', () => {
		const gallery = mount({ ...STATE, footer: [{ id: 'noFill', label: 'No Fill' }] });
		expect(gallery.querySelector('.footer-color-input')).toBeNull();
	});
});

describe('office-ui-gallery footer command that asks for a picture', () => {
	const state: OfficeGalleryState = {
		...STATE,
		footer: [{ id: 'picture', label: 'Picture...', input: 'picture', maxBytes: 4 }],
	};

	/** Press the command and answer its file dialog with `file`, or cancel it. */
	function answer(gallery: Gallery, file: File | undefined): void {
		const prototype = HTMLInputElement.prototype;
		const own = Object.getOwnPropertyDescriptor(prototype, 'click');
		const opened: HTMLInputElement[] = [];
		Object.defineProperty(prototype, 'click', {
			configurable: true,
			writable: true,
			value(this: HTMLInputElement) {
				opened.push(this);
			},
		});
		try {
			footer(gallery, 'picture')!.click();
		} finally {
			if (own) Object.defineProperty(prototype, 'click', own);
			else Reflect.deleteProperty(prototype, 'click');
		}
		const [input] = opened;
		expect(input?.type).toBe('file');
		expect(input?.accept).toContain('image/png');
		if (file) Object.defineProperty(input!, 'files', { value: [file] });
		input!.dispatchEvent(new Event(file ? 'change' : 'cancel'));
	}

	function refusals(gallery: Gallery): unknown[] {
		const out: unknown[] = [];
		gallery.addEventListener('office-gallery-picture-refused', (event) =>
			out.push((event as CustomEvent).detail),
		);
		return out;
	}

	it('picks the chosen file as a data URL', async () => {
		const gallery = mount(state);
		const [out, refused] = [picks(gallery), refusals(gallery)];
		answer(gallery, new File(['abc'], 'a.png', { type: 'image/png' }));
		expect(gallery.open).toBe(false);
		await vi.waitFor(() => expect(out).toHaveLength(1));
		expect(out).toEqual([
			{ gallery: 'shading', itemId: 'picture', action: 'data:image/png;base64,YWJj' },
		]);
		expect(refused).toEqual([]);
	});

	it.each([
		['too large', new File(['abcde'], 'a.png', { type: 'image/png' })],
		['not a raster picture', new File(['<a/>'], 'a.svg', { type: 'image/svg+xml' })],
		['empty', new File([], 'a.png', { type: 'image/png' })],
	])('reports a file that is %s', async (_name, file) => {
		const gallery = mount(state);
		const [out, refused] = [picks(gallery), refusals(gallery)];
		answer(gallery, file);
		await vi.waitFor(() => expect(refused).toHaveLength(1));
		expect(refused).toEqual([{ gallery: 'shading', itemId: 'picture', maxBytes: 4 }]);
		expect(out).toEqual([]);
	});

	it('does nothing when the dialog is cancelled', async () => {
		const gallery = mount(state);
		const [out, refused] = [picks(gallery), refusals(gallery)];
		answer(gallery, undefined);
		await new Promise((resolve) => setTimeout(resolve, 0));
		expect([...out, ...refused]).toEqual([]);
	});
});

describe('office-ui-gallery labelled list sections', () => {
	it('shows each entry on its own row with its name beside the preview', () => {
		const gallery = mount({
			...STATE,
			footer: [],
			sections: [
				{
					list: true,
					columns: 4,
					tileWidth: 20,
					tileHeight: 20,
					items: [
						{ id: 'top', label: 'Top Border', preview: swatch },
						{ id: 'bottom', label: 'Bottom Border', preview: swatch },
					],
				},
			],
		});
		const section = gallery.querySelector('.section')!;
		expect(section.classList.contains('list')).toBe(true);
		expect(section.querySelector<HTMLElement>('.grid')!.style.gridTemplateColumns).toContain(
			'repeat(1',
		);
		const labels = [...gallery.querySelectorAll('.tile .tile-label')].map(
			(node) => node.textContent,
		);
		expect(labels).toEqual(['Top Border', 'Bottom Border']);
	});
});
