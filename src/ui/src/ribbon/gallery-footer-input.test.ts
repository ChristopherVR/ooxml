import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import type { OfficeGalleryState } from '../controls';
import { registerOfficeUi } from '../index';

beforeAll(() => registerOfficeUi());
afterEach(() => {
	vi.unstubAllGlobals();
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

	it('leaves Eyedropper out where the browser has no EyeDropper', () => {
		const gallery = mount();
		expect(footer(gallery, 'dropper')).toBeNull();
		expect(footer(gallery, 'noFill')).not.toBeNull();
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
