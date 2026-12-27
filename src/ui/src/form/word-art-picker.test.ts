// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { DrawingTextWarp, WordArtStyle } from 'ooxml-core/drawingml';
import type { OfficeUiColorGrid } from './color-grid';
import { createWordArtGradientEditor } from './word-art-gradient-editor';
import { createWordArtHandles } from './word-art-handles';

afterEach(() => document.body.replaceChildren());

const button = (root: Element, name: string) =>
	Array.from(root.querySelectorAll('button')).find((item) => item.textContent === name)!;

describe('WordArt gradient editor', () => {
	function editor(style: WordArtStyle) {
		const onChange = vi.fn();
		const control = createWordArtGradientEditor(document, {
			locale: 'en',
			theme: { scheme: (name) => (name === 'accent1' ? '#123456' : undefined) },
			onChange,
		});
		document.body.append(control.element);
		control.update(style);
		return { control, onChange };
	}

	it('turns a solid fill into a gradient and back', () => {
		const { control, onChange } = editor({ fill: '112233' });
		const toggle = control.element.querySelector<HTMLInputElement>('input[type=checkbox]')!;
		expect(toggle.checked).toBe(false);
		toggle.click();
		expect(onChange).toHaveBeenLastCalledWith({
			fill: '112233',
			gradient: { end: 'FFFFFF', angle: 5400000 },
		});
		toggle.click();
		expect(onChange).toHaveBeenLastCalledWith({ fill: '112233' });
	});

	it('gives a solid fill a theme colour, which a gradient starts from', () => {
		const { control, onChange } = editor({ fill: '112233' });
		const grid = control.element.querySelector<OfficeUiColorGrid>('office-ui-color-grid')!;
		expect(grid.label).toBe('Fill color');
		const detail = { color: '#123456', source: 'theme', label: 'Accent 1', theme: { column: 4 } };
		grid.dispatchEvent(new CustomEvent('office-color-pick', { detail }));
		const accent = { kind: 'scheme', value: 'accent1', transforms: [] };
		expect(onChange).toHaveBeenLastCalledWith({ fill: '123456', fillColor: accent });
		expect(grid.selectedTheme).toEqual({ column: 4 });
		const toggle = control.element.querySelector<HTMLInputElement>('input[type=checkbox]')!;
		toggle.click();
		expect(onChange.mock.lastCall?.[0]).toMatchObject({
			gradient: { stops: [{ position: 0, color: accent }, { position: 100000 }] },
		});
		toggle.click();
		expect(onChange).toHaveBeenLastCalledWith({ fill: '123456', fillColor: accent });
		grid.dispatchEvent(
			new CustomEvent('office-color-pick', {
				detail: { color: '#ff0000', source: 'standard', label: 'Red' },
			}),
		);
		expect(onChange).toHaveBeenLastCalledWith({ fill: 'FF0000' });
	});

	it('keeps the path and the transparent stops of a gradient of Office', () => {
		const srgb = (value: string, alpha?: string) => ({
			...{ kind: 'srgb' as const, value },
			transforms: alpha ? [{ name: 'alpha', value: alpha }] : [],
		});
		const { control, onChange } = editor({
			fill: '000000',
			gradient: {
				...{ end: 'FFFFFF', angle: 0, path: 'circle', focus: [50000, 50000, 50000, 50000] },
				stops: [
					{ position: 0, color: srgb('000000', '40000') },
					{ position: 100000, color: srgb('FFFFFF') },
				],
			},
		});
		const [position, angle] =
			control.element.querySelectorAll<HTMLInputElement>('input[type=number]');
		expect(angle!.parentElement!.hidden).toBe(true);
		const grid = control.element.querySelector<OfficeUiColorGrid>('office-ui-color-grid')!;
		grid.dispatchEvent(
			new CustomEvent('office-color-pick', {
				detail: { color: '#ff0000', source: 'standard', label: 'Red' },
			}),
		);
		position!.value = '10';
		position!.dispatchEvent(new Event('change'));
		expect(onChange.mock.lastCall?.[0]).toMatchObject({
			gradient: {
				...{ path: 'circle', focus: [50000, 50000, 50000, 50000] },
				stops: [{ position: 10000, color: srgb('FF0000', '40000') }, { position: 100000 }],
			},
		});
	});

	it('adds a stop between two others and moves it', () => {
		const { control, onChange } = editor({
			fill: '000000',
			gradient: { end: 'FFFFFF', angle: 0 },
		});
		button(control.element, 'Add stop').click();
		expect(onChange.mock.lastCall?.[0].gradient.stops).toMatchObject([
			{ position: 0 },
			{ position: 50000, color: { value: '808080' } },
			{ position: 100000 },
		]);
		const position = control.element.querySelector<HTMLInputElement>('input[type=number]')!;
		position.value = '25';
		position.dispatchEvent(new Event('change'));
		expect(onChange.mock.lastCall?.[0].gradient.stops[1].position).toBe(25000);
		button(control.element, 'Remove stop').click();
		expect(onChange.mock.lastCall?.[0].gradient.stops).toBeUndefined();
		expect(button(control.element, 'Remove stop').disabled).toBe(true);
	});

	it('stores a theme swatch as a theme colour with its variant', () => {
		const { control, onChange } = editor({
			fill: '000000',
			gradient: { end: 'FFFFFF', angle: 0 },
		});
		const grid = control.element.querySelector<OfficeUiColorGrid>('office-ui-color-grid')!;
		grid.dispatchEvent(
			new CustomEvent('office-color-pick', {
				detail: {
					color: '#123456',
					source: 'theme',
					label: 'Accent 1',
					theme: { column: 4, variant: { kind: 'lighter', percent: 40 } },
				},
			}),
		);
		expect(onChange.mock.lastCall?.[0].gradient.stops[0].color).toEqual({
			kind: 'scheme',
			value: 'accent1',
			transforms: [
				{ name: 'lumMod', value: '60000' },
				{ name: 'lumOff', value: '40000' },
			],
		});
	});
});

describe('WordArt adjustment handles', () => {
	function handles(warp: DrawingTextWarp) {
		const onCommit = vi.fn();
		const onPreview = vi.fn();
		const control = createWordArtHandles(document, { locale: 'de', onCommit, onPreview });
		document.body.append(control.element);
		control.element.getBoundingClientRect = () => new DOMRect(0, 0, 200, 100);
		control.update(warp);
		return { control, onCommit, onPreview };
	}
	const pointer = (type: string, x: number, y: number) =>
		new PointerEvent(type, { clientX: x, clientY: y, pointerId: 1, button: 0, bubbles: true });

	it('drags an adjustment and commits it once', () => {
		const { control, onCommit, onPreview } = handles({ preset: 'textInflate', guides: [] });
		const handle = control.element.querySelector('button')!;
		expect(handle.getAttribute('aria-label')).toBe('Anpassung 1');
		handle.dispatchEvent(pointer('pointerdown', 0, 18));
		handle.dispatchEvent(pointer('pointermove', 0, 10));
		expect(onPreview).toHaveBeenCalledOnce();
		expect(onCommit).not.toHaveBeenCalled();
		handle.dispatchEvent(pointer('pointerup', 0, 10));
		expect(onCommit).toHaveBeenCalledExactlyOnceWith({
			preset: 'textInflate',
			guides: [{ name: 'adj', formula: 'val 10000' }],
		});
	});

	it('moves with the arrow keys without moving the object under it', () => {
		const { control, onCommit } = handles({ preset: 'textInflate', guides: [] });
		const outer = vi.fn();
		document.body.addEventListener('keydown', outer, { once: true });
		const event = new KeyboardEvent('keydown', { key: 'ArrowUp', bubbles: true, cancelable: true });
		control.element.querySelector('button')!.dispatchEvent(event);
		document.body.removeEventListener('keydown', outer);
		expect(outer).not.toHaveBeenCalled();
		expect(event.defaultPrevented).toBe(true);
		expect(onCommit.mock.lastCall?.[0].guides).toEqual([{ name: 'adj', formula: 'val 18550' }]);
	});

	it('puts the drawing back when a drag is cancelled', () => {
		const { control, onCommit, onPreview } = handles({ preset: 'textWave1', guides: [] });
		const handle = control.element.querySelectorAll('button')[1]!;
		handle.dispatchEvent(pointer('pointerdown', 100, 100));
		handle.dispatchEvent(pointer('pointermove', 110, 100));
		handle.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		expect(onPreview.mock.lastCall?.[0]).toEqual({ preset: 'textWave1', guides: [] });
		expect(onCommit).not.toHaveBeenCalled();
	});
});
