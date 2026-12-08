import { describe, expect, it } from 'vitest';
import { detectDocumentFormat, loadDocument } from './detect';
import { ODF_OFFICE } from './odf-mimetype';

const encoder = new TextEncoder();
const textMime = 'application/vnd.oasis.opendocument.text';

describe('flat OpenDocument format detection', () => {
	it('opens flat text with a non-ASCII namespace prefix and quoted root attributes', async () => {
		const xml = `<?xml version="1.0"?>
<!-- Document exported from an XML editor. -->
<ô:document xmlns:ô = '${ODF_OFFICE}' xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
	ô:mimetype = "${textMime}" t:label='Page > 1'>
	<ô:body><ô:text><t:p>Budget notes</t:p></ô:text></ô:body>
</ô:document>`;
		const bytes = encoder.encode(xml);
		expect(detectDocumentFormat(bytes)).toBe('fodt');
		const loaded = await loadDocument(bytes);
		expect(loaded.model.blocks[0]).toMatchObject({ runs: [{ text: 'Budget notes' }] });
	});

	it('keeps support for templates and for text with no MIME attribute', () => {
		expect(
			detectDocumentFormat(
				encoder.encode(
					`<document xmlns="${ODF_OFFICE}" xmlns:o="${ODF_OFFICE}" o:mimetype="${textMime}-template"/>`,
				),
			),
		).toBe('fodt');
		expect(detectDocumentFormat(encoder.encode(`<document xmlns='${ODF_OFFICE}'/>`))).toBe('fodt');
	});

	it('does not mistake a flat spreadsheet for a text document', () => {
		expect(() =>
			detectDocumentFormat(
				encoder.encode(
					`<o:document xmlns:o="${ODF_OFFICE}" o:mimetype="application/vnd.oasis.opendocument.spreadsheet"/>`,
				),
			),
		).toThrow('Unsupported file');
	});
});
