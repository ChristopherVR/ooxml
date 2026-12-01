import { describe, expect, it } from 'vitest';
import { pdfPictureResource } from './pdf-picture-resource';
import { buildVectorPdf, PdfVectorPage } from './pdf-vector';

/** Minimal valid 4-component CMYK JPEG header with optional Adobe APP14 marker. */
function makeCmykJpeg(withAdobeApp14: boolean): Uint8Array {
	const parts: number[] = [0xff, 0xd8]; // SOI
	if (withAdobeApp14) {
		// APP14: length=14, "Adobe\0", version=100, flags0=0, flags1=0, transform=2 (YCCK)
		parts.push(
			0xff,
			0xee,
			0x00,
			0x0e,
			0x41,
			0x64,
			0x6f,
			0x62,
			0x65,
			0x00,
			0x00,
			0x64,
			0x00,
			0x00,
			0x00,
			0x02,
		);
	}
	// SOF0: length=20 (8 + 3*4), precision=8, height=2, width=2, components=4
	parts.push(
		0xff,
		0xc0,
		0x00,
		0x14,
		0x08,
		0x00,
		0x02,
		0x00,
		0x02,
		0x04,
		1,
		0x11,
		0,
		2,
		0x11,
		0,
		3,
		0x11,
		0,
		4,
		0x11,
		0,
	);
	// SOS: length=14 (6 + 2*4), 4 components, spectral 0..63, approx 0, plus 1 dummy scan byte
	parts.push(0xff, 0xda, 0x00, 0x0e, 0x04, 1, 0, 2, 0, 3, 0, 4, 0, 0, 63, 0, 0x00);
	// EOI
	parts.push(0xff, 0xd9);
	return Uint8Array.from(parts);
}

describe('CMYK JPEG passthrough in PDF export', () => {
	it('preserves 4-component Adobe CMYK/YCCK JPEGs with DeviceCMYK and inverted Decode array', () => {
		const jpeg = makeCmykJpeg(true);
		const resource = pdfPictureResource(jpeg);
		expect(resource).toBeDefined();
		expect(resource?.filter).toBe('DCTDecode');
		expect(resource?.colorSpace).toBe('DeviceCMYK');
		expect(resource?.decode).toEqual([1, 0, 1, 0, 1, 0, 1, 0]);

		const page = new PdfVectorPage(100, 100);
		page.drawImage(resource!);
		const text = new TextDecoder('latin1').decode(buildVectorPdf([page]));
		expect(text).toContain('/ColorSpace /DeviceCMYK');
		expect(text).toContain('/Filter /DCTDecode');
		expect(text).toContain('/Decode [1 0 1 0 1 0 1 0]');
	});

	it('preserves standard 4-component CMYK JPEGs without an inverted Decode array', () => {
		const jpeg = makeCmykJpeg(false);
		const resource = pdfPictureResource(jpeg);
		expect(resource?.colorSpace).toBe('DeviceCMYK');
		expect(resource?.decode).toBeUndefined();
	});
});
