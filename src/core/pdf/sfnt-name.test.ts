import { describe, expect, it } from 'vitest';
import { familyName, openPdf } from './index';
import { readSfntNames } from './sfnt-name';

/** Builds a minimal valid sfnt binary containing only a `name` table. */
function makeSfntWithNames(
	records: {
		platformId: number;
		encodingId: number;
		languageId: number;
		nameId: number;
		value: string;
	}[],
	version: number = 0x00010000,
): Uint8Array {
	const encoded = records.map((rec) => {
		if (rec.platformId === 1) {
			return Uint8Array.from(rec.value, (ch) => ch.charCodeAt(0) & 0xff);
		}
		const bytes = new Uint8Array(rec.value.length * 2);
		for (let i = 0; i < rec.value.length; i++) {
			const code = rec.value.charCodeAt(i);
			bytes[i * 2] = (code >> 8) & 0xff;
			bytes[i * 2 + 1] = code & 0xff;
		}
		return bytes;
	});
	const storageOffset = 6 + records.length * 12;
	const stringsLen = encoded.reduce((sum, b) => sum + b.length, 0);
	const nameTableLen = storageOffset + stringsLen;
	const headerLen = 12 + 16; // sfnt header + 1 table record
	const out = new Uint8Array(headerLen + nameTableLen);
	const view = new DataView(out.buffer);
	view.setUint32(0, version);
	view.setUint16(4, 1); // numTables
	// 'name' table record
	view.setUint32(12, 0x6e616d65);
	view.setUint32(20, headerLen);
	view.setUint32(24, nameTableLen);
	// name table header
	view.setUint16(headerLen, 0); // format 0
	view.setUint16(headerLen + 2, records.length);
	view.setUint16(headerLen + 4, storageOffset);
	let strPos = 0;
	records.forEach((rec, i) => {
		const at = headerLen + 6 + i * 12;
		const bytes = encoded[i]!;
		view.setUint16(at, rec.platformId);
		view.setUint16(at + 2, rec.encodingId);
		view.setUint16(at + 4, rec.languageId);
		view.setUint16(at + 6, rec.nameId);
		view.setUint16(at + 8, bytes.length);
		view.setUint16(at + 10, strPos);
		out.set(bytes, headerLen + storageOffset + strPos);
		strPos += bytes.length;
	});
	return out;
}

/** Builds a minimal single-page PDF with an embedded TrueType font (`FontFile2`). */
function makePdfWithEmbeddedFont(baseFont: string, sfnt: Uint8Array, fontWeight = 400): Uint8Array {
	const content = `BT /F1 11 Tf 72 720 Td (Hello) Tj ET`;
	const enc = new TextEncoder();
	const parts: Uint8Array[] = [];
	const offsets: number[] = [0];
	let length = 0;
	const push = (chunk: string | Uint8Array) => {
		const bytes = typeof chunk === 'string' ? enc.encode(chunk) : chunk;
		parts.push(bytes);
		length += bytes.length;
	};
	const addObj = (id: number, body: string | Uint8Array[]) => {
		offsets[id] = length;
		push(`${id} 0 obj\n`);
		if (typeof body === 'string') push(body);
		else for (const b of body) push(b);
		push('\nendobj\n');
	};
	push('%PDF-1.4\n');
	addObj(1, '<< /Type /Catalog /Pages 2 0 R >>');
	addObj(2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>');
	addObj(
		3,
		'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
	);
	addObj(4, `<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
	addObj(
		5,
		`<< /Type /Font /Subtype /TrueType /BaseFont /ABCDEF+${baseFont} /FirstChar 32 /LastChar 122 /Widths [${Array(91).fill(500).join(' ')}] /FontDescriptor 6 0 R >>`,
	);
	addObj(
		6,
		`<< /Type /FontDescriptor /FontName /ABCDEF+${baseFont} /Flags 32 /FontWeight ${fontWeight} /FontFile2 7 0 R >>`,
	);
	addObj(7, [
		enc.encode(`<< /Length ${sfnt.length} >>\nstream\n`),
		sfnt,
		enc.encode('\nendstream'),
	]);

	const xref = length;
	push(`xref\n0 ${offsets.length}\n0000000000 65535 f \n`);
	for (let i = 1; i < offsets.length; i++) {
		push(`${String(offsets[i]!).padStart(10, '0')} 00000 n \n`);
	}
	push(`trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
	const out = new Uint8Array(length);
	let pos = 0;
	for (const part of parts) {
		out.set(part, pos);
		pos += part.length;
	}
	return out;
}

describe('sfnt name table and PDF font family names (#610)', () => {
	it('reads nameID 1 and nameID 2 from TrueType and OpenType CFF name tables', () => {
		const ttf = makeSfntWithNames([
			{ platformId: 1, encodingId: 0, languageId: 0, nameId: 1, value: 'Mac Fallback' },
			{ platformId: 3, encodingId: 1, languageId: 0x0409, nameId: 1, value: 'Calibri Light' },
			{ platformId: 3, encodingId: 1, languageId: 0x0409, nameId: 2, value: 'Regular' },
		]);
		expect(readSfntNames(ttf)).toEqual({ family: 'Calibri Light', subfamily: 'Regular' });

		const otf = makeSfntWithNames(
			[
				{
					platformId: 3,
					encodingId: 1,
					languageId: 0x0409,
					nameId: 1,
					value: 'Bricolage Grotesque 14pt',
				},
				{ platformId: 3, encodingId: 1, languageId: 0x0409, nameId: 2, value: 'Regular' },
			],
			0x4f54544f, // 'OTTO'
		);
		expect(readSfntNames(otf)).toEqual({
			family: 'Bricolage Grotesque 14pt',
			subfamily: 'Regular',
		});

		expect(readSfntNames(new Uint8Array([0, 1, 2]))).toBeUndefined();
	});

	it('rebuilds Windows family names accurately when no embedded name table is present', () => {
		const cases: [string, string][] = [
			['Calibri-Light', 'Calibri Light'],
			['Calibri-LightItalic', 'Calibri Light'],
			['SegoeUI-Semibold', 'Segoe UI Semibold'],
			['SegoeUI-SemiboldItalic', 'Segoe UI Semibold'],
			['FranklinGothic-Medium', 'Franklin Gothic Medium'],
			['GillSansMT', 'Gill Sans MT'],
			['TwCenMT-Regular', 'Tw Cen MT'],
			['OCRAExtended', 'OCR A Extended'],
			['MS-Gothic', 'MS Gothic'],
			['BricolageGrotesque14pt-Regular', 'Bricolage Grotesque 14pt'],
			['ArialMT', 'Arial'],
			['Arial-BoldMT', 'Arial'],
			['TimesNewRomanPS-BoldItalicMT', 'Times New Roman'],
			['CenturyGothic', 'Century Gothic'],
			['TrebuchetMS-Bold', 'Trebuchet MS'],
			['YuGothicUI-Regular', 'Yu Gothic UI'],
		];
		for (const [pdfName, expected] of cases) {
			expect(familyName(pdfName)).toBe(expected);
		}
	});

	it('reads family and GDI bold/italic from embedded FontFile2 name table', async () => {
		const sfnt = makeSfntWithNames([
			{ platformId: 3, encodingId: 1, languageId: 0x0409, nameId: 1, value: 'Segoe UI Semibold' },
			{ platformId: 3, encodingId: 1, languageId: 0x0409, nameId: 2, value: 'Regular' },
		]);
		const pdf = makePdfWithEmbeddedFont('SegoeUI-Semibold', sfnt, 600);
		const reader = await openPdf(pdf);
		const page = await reader.page(0);
		expect(page.spans[0]!.font).toMatchObject({
			family: 'Segoe UI Semibold',
			bold: false,
			italic: false,
		});
	});
});
