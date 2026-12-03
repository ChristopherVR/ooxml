import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { oversizedAppXml } from '../__fixtures__/oversized-app';
import { oversizedAppPropertiesEntry } from '../property-part-entry';
import {
	MAX_PROPERTY_PART_BYTES,
	isOversizedPropertyPart,
	oversizedPropertyPartWarning,
} from './index';

describe('property part bound', () => {
	it('is one MiB, inclusive', () => {
		expect(MAX_PROPERTY_PART_BYTES).toBe(1024 * 1024);
		expect(isOversizedPropertyPart(MAX_PROPERTY_PART_BYTES)).toBe(false);
		expect(isOversizedPropertyPart(MAX_PROPERTY_PART_BYTES + 1)).toBe(true);
		expect(oversizedPropertyPartWarning('docProps/app.xml')).toContain('saved unchanged');
	});

	it('judges a zip entry by its declared size, without inflating it', async () => {
		const zip = new JSZip();
		zip.file('docProps/app.xml', oversizedAppXml(MAX_PROPERTY_PART_BYTES + 1));
		const big = await JSZip.loadAsync(
			await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
		);
		expect(oversizedAppPropertiesEntry(big)).toBe(true);
		zip.file('docProps/app.xml', oversizedAppXml(1000));
		const small = await JSZip.loadAsync(await zip.generateAsync({ type: 'uint8array' }));
		expect(oversizedAppPropertiesEntry(small)).toBe(false);
		expect(oversizedAppPropertiesEntry(new JSZip())).toBe(false);
	});
});
