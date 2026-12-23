// @vitest-environment jsdom
import { PptxHandler } from 'ooxml-core/pptx';
import { afterEach, expect, it, vi } from 'vitest';
import type { OfficeUiCheckbox } from '../../form/checkbox';
import { pickReuseSlides } from './ribbon-deck-insert';

afterEach(() => document.body.replaceChildren());

async function deck(): Promise<File> {
	const { handler, data, createSlide } = await PptxHandler.createBlank();
	data.slides = [createSlide('Blank').addText('First').build()];
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return new File([bytes.slice()], 'source.pptx');
}

it.each([true, false])('Reuse Slides: Keep Source Formatting %s', async (keepSource) => {
	const host = document.body.appendChild(document.createElement('div'));
	const picked = pickReuseSlides(host, (_key, fallback) => fallback);
	const boxes = () => [...host.querySelectorAll<OfficeUiCheckbox>('pptx-ui-checkbox')];
	const keep = boxes().find((box) => box.getAttribute('aria-label') === 'Keep Source Formatting')!;
	expect(keep.checked).toBe(true);
	keep.checked = keepSource;

	const file = host.querySelector<HTMLInputElement>('input[type=file]')!;
	Object.defineProperty(file, 'files', { value: [await deck()] });
	file.dispatchEvent(new Event('change'));
	await vi.waitFor(() => expect(boxes()).toHaveLength(2), 20_000);
	const slide = boxes().find((box) => box !== keep)!;
	slide.checked = true;
	slide.dispatchEvent(new Event('change', { bubbles: true }));
	const footer = host.querySelector('office-ui-dialog-footer')!;
	await vi.waitFor(() => {
		const insert = [...(footer.shadowRoot ?? footer).querySelectorAll('button')].find(
			(button) => button.textContent?.trim() === 'Insert',
		)!;
		expect(insert.disabled).toBe(false);
		insert.click();
	});
	expect(await picked).toMatchObject({
		indexes: [0],
		options: { useDestinationTheme: !keepSource },
	});
});
