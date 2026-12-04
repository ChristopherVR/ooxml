import { describe, expect, it } from 'vitest';
import { buildPdf, stream } from '../../pdf/test-support/build';
import { importPdf } from './index';

/** Builds a PDF with 1 or 2 A4 pages, each drawing an image XObject at (x, yFromTop, w, h) and body text. */
function pdfWithImage(
	pages: { imgX: number; imgY: number; imgW: number; imgH: number; text: string; textY: number }[],
): Uint8Array {
	const W = 595;
	const H = 842;
	// 2x2 solid blue RGB image (12 bytes)
	const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
	const objects: (string | Uint8Array)[] = [
		'<< /Type /Catalog /Pages 2 0 R >>',
		'', // placeholder for /Pages (2 0 R)
		'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', // 3 0 R
		stream(
			'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
			rgb,
		), // 4 0 R
	];
	const kids: string[] = [];
	for (const p of pages) {
		const pageObj = objects.length + 1;
		const contentObj = pageObj + 1;
		kids.push(`${pageObj} 0 R`);
		// PDF y-axis is bottom-up: image bottom is H - (imgY + imgH), baseline is H - textY.
		const imgBottom = H - (p.imgY + p.imgH);
		const ops = [
			`q ${p.imgW} 0 0 ${p.imgH} ${p.imgX} ${imgBottom} cm /Im1 Do Q`,
			`BT /F1 11 Tf 71 ${H - p.textY} Td (${p.text}) Tj ET`,
		].join('\n');
		objects.push(
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${W} ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents ${contentObj} 0 R >>`,
		);
		objects.push(stream('', ops));
	}
	objects[1] = `<< /Type /Pages /Count ${kids.length} /Kids [${kids.join(' ')}] >>`;
	return buildPdf(objects);
}

describe('PDF import picture placement (#568, #569)', () => {
	it('keeps a picture drawn over text (a signature) where it was instead of pushing the text down', async () => {
		const pdf = pdfWithImage([
			{
				imgX: 90,
				imgY: 300,
				imgW: 80,
				imgH: 60,
				text: 'Closing line under the signature',
				textY: 330,
			},
		]);
		const { model } = await importPdf(pdf);
		expect(model.blocks).toHaveLength(1);
		const first = model.blocks[0]!;
		if (first.type !== 'paragraph') throw new Error('paragraph expected');
		const image = first.runs.find((r) => r.image)?.image;
		expect(image?.anchored).toBe(true);
		expect(image?.placement?.behindText).toBeFalsy();
		expect(first.runs.map((r) => r.text).join('')).toContain('Closing line under the signature');
	});

	it('anchors a single-page header-band picture at its PDF coordinates without pushing text down (#568)', async () => {
		const pdf = pdfWithImage([
			{ imgX: 71, imgY: 35, imgW: 113, imgH: 45, text: 'Body starts at 89 pt', textY: 100 },
		]);
		const { model } = await importPdf(pdf);
		// Body should have 1 paragraph (the text), NOT an inline picture paragraph before it.
		expect(model.blocks).toHaveLength(1);
		const first = model.blocks[0]!;
		expect(first.type).toBe('paragraph');
		if (first.type === 'paragraph') {
			const imgRun = first.runs.find((r) => r.image);
			expect(imgRun?.image?.anchored).toBe(true);
			expect(imgRun?.image?.placement?.behindText).toBeFalsy();
			expect(imgRun?.image?.widthPx).toBeCloseTo((113 * 96) / 72, 0);
			expect(imgRun?.image?.heightPx).toBeCloseTo((45 * 96) / 72, 0);
			expect(first.runs.map((r) => r.text).join('')).toContain('Body starts at 89 pt');
		}
	});

	it('moves a repeated header picture on a two-page PDF into the header once (#568)', async () => {
		const pdf = pdfWithImage([
			{ imgX: 71, imgY: 35, imgW: 113, imgH: 45, text: 'Page one body text.', textY: 100 },
			{ imgX: 71, imgY: 35, imgW: 113, imgH: 45, text: 'Page two body text.', textY: 100 },
		]);
		const { model, document } = await importPdf(pdf);
		// Header exists and holds the logo once; body has NO pictures at all.
		const header = model.sections?.[0]?.headers?.default;
		expect(header).toBeDefined();
		const headerPics = header!.blocks
			.flatMap((b) => (b.type === 'paragraph' ? b.runs : []))
			.filter((r) => r.image);
		expect(headerPics).toHaveLength(1);
		expect(headerPics[0]!.image?.anchored).toBe(true);
		const bodyPics = model.blocks
			.flatMap((b) => (b.type === 'paragraph' ? b.runs : []))
			.filter((r) => r.image);
		expect(bodyPics).toHaveLength(0);
		expect(document.media?.size).toBe(1);
	});

	it('keeps a page-sized picture behind the text as a full-size behindDoc anchor (#569)', async () => {
		const pdf = pdfWithImage([
			{ imgX: 0, imgY: 0, imgW: 595, imgH: 842, text: 'Letter text over letterhead.', textY: 120 },
		]);
		const { model } = await importPdf(pdf);
		expect(model.blocks).toHaveLength(1);
		const first = model.blocks[0]!;
		expect(first.type).toBe('paragraph');
		if (first.type === 'paragraph') {
			const img = first.runs.find((r) => r.image)?.image;
			expect(img?.anchored).toBe(true);
			expect(img?.placement?.behindText).toBe(true);
			// Full page width (595 pt = 793.3 px), NOT scaled down to text width.
			expect(img?.widthPx).toBeCloseTo((595 * 96) / 72, 0);
			expect(img?.heightPx).toBeCloseTo((842 * 96) / 72, 0);
		}
	});

	it('puts a repeated page-sized background letterhead into the header with behindDoc (#569)', async () => {
		const pdf = pdfWithImage([
			{ imgX: 0, imgY: 0, imgW: 595, imgH: 842, text: 'Page 1 letter text.', textY: 120 },
			{ imgX: 0, imgY: 0, imgW: 595, imgH: 842, text: 'Page 2 letter text.', textY: 120 },
		]);
		const { model, document } = await importPdf(pdf);
		const header = model.sections?.[0]?.headers?.default;
		expect(header).toBeDefined();
		const headerPic = header!.blocks
			.flatMap((b) => (b.type === 'paragraph' ? b.runs : []))
			.find((r) => r.image)?.image;
		expect(headerPic?.anchored).toBe(true);
		expect(headerPic?.placement?.behindText).toBe(true);
		expect(headerPic?.widthPx).toBeCloseTo((595 * 96) / 72, 0);
		expect(document.media?.size).toBe(1);
	});
});

describe('PDF import picture beside text', () => {
	it('anchors a picture that shares its rows with a line of text beside it', async () => {
		const pdf = pdfWithImage([
			{ imgX: 300, imgY: 400, imgW: 80, imgH: 40, text: 'Line beside the logo', textY: 420 },
		]);
		const { model } = await importPdf(pdf);
		const runs = model.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
		const image = runs.find((r) => r.image)?.image;
		expect(image?.anchored).toBe(true);
		expect(image?.placement?.behindText).toBeFalsy();
		expect(runs.map((r) => r.text).join('')).toContain('Line beside the logo');
	});
});

describe('PDF import pictures side by side', () => {
	it('keeps the taller of two pictures that share their rows in the flow and anchors the other', async () => {
		const H = 842;
		const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
		const ops: string[] = [];
		for (let top = 100, n = 1; top <= 640; top += 14, n++)
			ops.push(`BT /F1 11 Tf 71 ${H - top} Td (Lorem ipsum dolor sit amet, line ${n}.) Tj ET`);
		// Under the text, a small picture on the left and a taller one on the right, on the same rows.
		ops.push(`q 133 0 0 63 29 ${H - 723} cm /Im1 Do Q`);
		ops.push(`q 160 0 0 90 379 ${H - 742} cm /Im1 Do Q`);
		const pdf = buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				rgb,
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', ops.join('\n')),
		]);
		const { model } = await importPdf(pdf);
		const images = model.blocks
			.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
			.flatMap((run) => (run.image ? [run.image] : []));
		expect(images).toHaveLength(2);
		const [small, tall] = [...images].sort((a, b) => a.heightPx - b.heightPx);
		expect(small?.anchored).toBe(true);
		expect(tall?.anchored).toBeFalsy();
	});
	it('keeps a picture in each column of a two-column page in the flow, side by side', async () => {
		const H = 842;
		const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
		const line = (x: number, top: number, n: number) =>
			`BT /F1 11 Tf ${x} ${H - top} Td (Column text line number ${n} goes on here) Tj ET`;
		const ops: string[] = [];
		// Two columns (71 to 280 and 316 to 525), a figure in each on the same rows: each column
		// flows on its own, so neither figure stands beside the other.
		for (let top = 100, n = 1; top <= 600; top += 14, n++) {
			if (top < 300 || top > 420) ops.push(line(71, top, n));
			if (top < 300 || top > 400) ops.push(line(316, top, n));
		}
		ops.push(`q 200 0 0 90 71 ${H - 400} cm /Im1 Do Q`);
		ops.push(`q 200 0 0 70 316 ${H - 380} cm /Im1 Do Q`);
		const pdf = buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				rgb,
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', ops.join('\n')),
		]);
		const { model } = await importPdf(pdf);
		const images = model.blocks
			.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
			.flatMap((run) => (run.image ? [run.image] : []));
		expect(images).toHaveLength(2);
		expect(images.map((image) => image.anchored ?? false)).toEqual([false, false]);
	});
});

describe('PDF import picture in a column', () => {
	it('keeps a picture in the flow of its column when only the next column shares its rows', async () => {
		const H = 842;
		const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
		const line = (x: number, top: number, n: number) =>
			`BT /F1 11 Tf ${x} ${H - top} Td (Column text line number ${n} goes on here) Tj ET`;
		const ops: string[] = [];
		// Two columns (71 to 280 and 316 to 525); the picture fills the first between its lines.
		for (let top = 100, n = 1; top <= 600; top += 14, n++) {
			if (top < 300 || top > 420) ops.push(line(71, top, n));
			ops.push(line(316, top, n));
		}
		ops.push(`q 200 0 0 90 71 ${H - 400} cm /Im1 Do Q`);
		const pdf = buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				rgb,
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', ops.join('\n')),
		]);
		const { model } = await importPdf(pdf);
		const runs = model.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
		const image = runs.find((r) => r.image)?.image;
		expect(image).toBeDefined();
		expect(image?.anchored).toBeFalsy();
	});
});
