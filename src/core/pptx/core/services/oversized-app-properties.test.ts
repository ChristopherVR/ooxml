import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { oversizedAppXml, withAppProperties } from '../../../opc/__fixtures__/oversized-app';
import { MAX_PROPERTY_PART_BYTES } from '../../../opc/properties/index';
import { PptxHandler } from '../../index';

const DECK = fileURLToPath(
	new URL('../../__tests__/fixtures/custom-show-hyperlinks.pptx', import.meta.url),
);
const APP = 'docProps/app.xml';

async function roundTrip(xml: string) {
	const bytes = withAppProperties(new Uint8Array(readFileSync(DECK)), xml);
	const handler = new PptxHandler();
	const data = await handler.load(bytes.slice().buffer);
	const saved = await handler.save(data.slides);
	return { data, app: strFromU8(unzipSync(saved)[APP]!) };
}

// Issue 701: a 48 MB `docProps/app.xml` was parsed on every open and rewritten on every save.
describe('an extended-properties part over the property-part bound', () => {
	it('is not read on open and is saved byte for byte', async () => {
		const xml = oversizedAppXml(MAX_PROPERTY_PART_BYTES + 1);
		const { data, app } = await roundTrip(xml);
		expect(data.appProperties).toBeUndefined();
		expect(app).toBe(xml);
	});

	it('is still read and refreshed up to the bound', async () => {
		const xml = oversizedAppXml(MAX_PROPERTY_PART_BYTES - 1024);
		const { data, app } = await roundTrip(xml);
		expect(data.appProperties?.company).toBe('Contoso');
		expect(app).not.toBe(xml);
	});
});
