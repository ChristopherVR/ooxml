import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxPresentationProperties } from '../../core/types';

async function roundTrip(edit: PptxPresentationProperties, initial: PptxPresentationProperties) {
	const created = await PresentationBuilder.create();
	created.data.slides.push(created.createSlide('Blank').addText('Welcome').build());
	const first = await created.handler.save(created.data.slides, {
		presentationProperties: initial,
	});
	const reader = new PptxHandler();
	const loaded = await reader.load(Uint8Array.from(first).buffer);
	const saved = await reader.save(loaded.slides, { presentationProperties: edit });
	const reopened = await new PptxHandler().load(Uint8Array.from(saved).buffer);
	const zip = await JSZip.loadAsync(saved);
	const xml = await zip.file('ppt/presProps.xml')!.async('string');
	return { properties: reopened.presentationProperties, xml };
}

describe('Set Up Slide Show kiosk restart', () => {
	const kiosk = { showType: 'kiosk', kioskRestartTime: 45_000 } as const;

	it.each([
		[{ kioskRestartTime: 90_000 }, 90_000],
		[{ kioskRestartTime: 0 }, 0],
		[{ kioskRestartTime: 4_294_967_295 }, 4_294_967_295],
		[{ showType: 'kiosk', showWithNarration: false }, 45_000],
	] as const)('round-trips a kiosk edit %j', async (edit, restart) => {
		const { properties, xml } = await roundTrip(edit, kiosk);
		expect(properties).toMatchObject({ showType: 'kiosk', kioskRestartTime: restart });
		expect(xml).toContain(`<p:kiosk restart="${restart}"`);
	});

	it.each([1.5, -1, 4_294_967_296, Number.NaN])(
		'keeps the authored timer on an invalid edit %j',
		async (invalid) => {
			const { properties, xml } = await roundTrip(
				{ showType: 'kiosk', kioskRestartTime: invalid },
				kiosk,
			);
			expect(properties?.kioskRestartTime).toBe(45_000);
			expect(xml).toContain('<p:kiosk restart="45000"');
		},
	);

	it('does not switch a presented deck to kiosk when only a timer is supplied', async () => {
		const { properties, xml } = await roundTrip(
			{ kioskRestartTime: 90_000 },
			{
				showType: 'presented',
			},
		);
		expect(properties?.showType).toBe('presented');
		expect(xml).not.toContain('<p:kiosk');
	});

	it('does not carry the restart attribute into browse mode', async () => {
		const { properties, xml } = await roundTrip(
			{
				showType: 'browsed',
				kioskRestartTime: 90_000,
			},
			kiosk,
		);
		expect(properties?.showType).toBe('browsed');
		expect(xml).not.toContain('<p:kiosk');
	});
});
