import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { oversizedAppXml, withAppProperties } from '../opc/__fixtures__/oversized-app';
import { MAX_PROPERTY_PART_BYTES } from '../opc/properties/index';
import { loadDocx } from './parse';
import { docx, p } from './test-support/compare-docs';

const appOf = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('docProps/app.xml')!.async('string');

// Issue 701: a 92 KB package held a 48 MB `docProps/app.xml`, inflated and parsed on every open.
describe('extended properties over the property-part bound', () => {
	it('are not read on open, are reported, and are saved byte for byte', async () => {
		const xml = oversizedAppXml(MAX_PROPERTY_PART_BYTES + 1);
		const bytes = withAppProperties(await docx(p('x')), xml);
		const loaded = await loadDocx(bytes);
		expect(loaded.model.packageProperties?.app.template).toBeUndefined();
		expect(loaded.model.packageProperties?.app.company).toBeUndefined();
		expect(loaded.model.packageInformation?.company).toBeUndefined();
		expect(loaded.model.warnings).toContain(
			'The document properties part docProps/app.xml is larger than 1 MiB; its properties are not read, and the part is saved unchanged.',
		);
		expect(await appOf(await loaded.save())).toBe(xml);
	});

	it('are still read up to the bound', async () => {
		const xml = oversizedAppXml(MAX_PROPERTY_PART_BYTES - 1024);
		const loaded = await loadDocx(withAppProperties(await docx(p('x')), xml));
		expect(loaded.model.packageProperties?.app.company).toBe('Contoso');
		expect(loaded.model.packageInformation?.company).toBe('Contoso');
		expect(loaded.model.warnings.some((w) => w.includes('docProps/app.xml'))).toBe(false);
	});
});
