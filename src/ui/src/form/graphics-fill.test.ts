// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { DrawingPictureEffect } from 'ooxml-core/drawingml';
import type { OfficeUiColorGrid } from './color-grid';
import { pickGraphicsFill } from './graphics-fill';

afterEach(() => document.body.replaceChildren());

const accent2 = { kind: 'scheme' as const, value: 'accent2', transforms: [] };
const filled: DrawingPictureEffect[] = [{ kind: 'standard', name: 'clrRepl', colors: [accent2] }];

function open(effects?: DrawingPictureEffect[]) {
	const result = pickGraphicsFill(document.body, effects, {
		heading: 'Graphics Fill',
		reset: 'No Recolor',
		cancel: 'Cancel',
		close: 'Close',
		apply: 'OK',
		locale: 'en',
		theme: { scheme: (name) => ({ accent1: '#123456', accent2: '#abcdef' })[name] },
	});
	const grid = document.querySelector<OfficeUiColorGrid>('office-ui-color-grid')!;
	const footer = document.querySelector<
		HTMLElement & { state: { actions: { disabled?: boolean }[] } }
	>('office-ui-dialog-footer')!;
	return {
		result,
		grid,
		reset: document.querySelector<HTMLButtonElement>('button')!,
		canApply: () => !footer.state.actions[1]!.disabled,
		pick: (detail: object) => grid.dispatchEvent(new CustomEvent('office-color-pick', { detail })),
		apply: () =>
			footer.dispatchEvent(
				new CustomEvent('office-dialog-footer-request', { detail: { id: 'insert' } }),
			),
	};
}

describe('pickGraphicsFill', () => {
	it('stores a theme swatch as the theme colour, with its variant', async () => {
		const dialog = open();
		expect(dialog.grid.label).toBe('Fill color');
		expect(dialog.reset.disabled).toBe(true);
		expect(dialog.canApply()).toBe(false);
		dialog.pick({
			color: '#345678',
			source: 'theme',
			label: '',
			theme: { column: 4, variant: { kind: 'lighter', percent: 40 } },
		});
		expect(dialog.canApply()).toBe(true);
		dialog.apply();
		expect(await dialog.result).toEqual({
			standard: {
				name: 'clrRepl',
				colors: [
					{
						kind: 'scheme',
						value: 'accent1',
						transforms: [
							{ name: 'lumMod', value: '60000' },
							{ name: 'lumOff', value: '40000' },
						],
					},
				],
			},
		});
	});

	it('marks the current theme colour and stores a standard one as it is', async () => {
		const dialog = open(filled);
		expect(dialog.grid.selectedTheme).toEqual({ column: 5 });
		dialog.pick({ color: '#ff0000', source: 'standard', label: 'Red' });
		dialog.apply();
		expect(await dialog.result).toMatchObject({
			standard: { colors: [{ kind: 'srgb', value: 'FF0000' }] },
		});
	});

	it('takes the fill off', async () => {
		const dialog = open(filled);
		dialog.reset.click();
		expect(await dialog.result).toEqual({ removeStandard: 'clrRepl' });
	});
});
