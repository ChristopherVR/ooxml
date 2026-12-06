import { describe, expect, it } from 'vitest';
import type { VisioDocument } from 'ooxml-core/visio';
import { visioFontChoices } from './font-choices';

describe('visioFontChoices', () => {
	it('offers the shared catalogue when a drawing lists no fonts', () => {
		const choices = visioFontChoices(undefined);
		expect(choices).toContain('Calibri');
		expect(choices).toContain('Times New Roman');
	});
	it('lists the drawing fonts first, once each', () => {
		const document = {
			fontFamilies: ['Segoe UI', 'Custom Face'],
			pages: [],
		} as unknown as VisioDocument;
		const choices = visioFontChoices(document);
		expect(choices.slice(0, 2)).toEqual(['Custom Face', 'Segoe UI']);
		expect(choices.filter((family) => family === 'Segoe UI')).toHaveLength(1);
	});
});
