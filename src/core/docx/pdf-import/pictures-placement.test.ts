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

describe('PDF import picture past the bottom margin', () => {
	it('anchors a tall picture that runs below the lowest text of the document', async () => {
		const H = 842;
		const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
		const line = (top: number, n: number) =>
			`BT /F1 11 Tf 71 ${H - top} Td (Lorem ipsum dolor sit amet, line ${n} of the body.) Tj ET`;
		// Page 1 is full down to 770 pt; page 2 holds a few lines and, under them, a decoration that
		// runs from 255 pt down to the bottom edge of the page.
		const page1 = Array.from({ length: 48 }, (_, i) => line(80 + i * 14.5, i + 1)).join('\n');
		const page2 =
			Array.from({ length: 8 }, (_, i) => line(120 + i * 14.5, i + 49)).join('\n') +
			`\nq 182 0 0 586 412 0 cm /Im1 Do Q`;
		const pdf = buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 2 /Kids [5 0 R 7 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				rgb,
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', page1),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 8 0 R >>`,
			stream('', page2),
		]);
		const { model } = await importPdf(pdf);
		const runs = model.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
		const image = runs.find((r) => r.image)?.image;
		expect(image).toBeDefined();
		expect(image?.anchored).toBe(true);
	});
	const onePage = (ops: string[]) =>
		buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]),
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', ops.join('\n')),
		]);
	const imageOf = async (pdf: Uint8Array) => {
		const { model } = await importPdf(pdf);
		const runs = model.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
		return runs.find((r) => r.image)?.image;
	};
	// Text from 100 pt down to 300 pt on the only page.
	const shortText = Array.from(
		{ length: 15 },
		(_, i) =>
			`BT /F1 11 Tf 71 ${842 - (100 + i * 14)} Td (Lorem ipsum dolor sit amet, line ${i + 1}.) Tj ET`,
	);

	it('keeps a figure under the text of a short one-page document in the flow', async () => {
		// The figure ends at 500 pt, far below the text but well above the bottom margin, which on
		// a single page is no deeper than the top one.
		const image = await imageOf(onePage([...shortText, 'q 300 0 0 180 71 342 cm /Im1 Do Q']));
		expect(image).toBeDefined();
		expect(image?.anchored).toBeFalsy();
	});

	it('anchors a decoration that runs down to the edge of a one-page document', async () => {
		const image = await imageOf(onePage([...shortText, 'q 182 0 0 442 412 0 cm /Im1 Do Q']));
		expect(image).toBeDefined();
		expect(image?.anchored).toBe(true);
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

describe('PDF import picture beside text, with short lines under it', () => {
	it('anchors a logo whose beside text stops with its rows, even when the lines under it end short', async () => {
		const H = 842;
		const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
		const line = (x: number, top: number, text: string) =>
			`BT /F1 11 Tf ${x} ${H - top} Td (${text}) Tj ET`;
		// A large logo at the top left, two lines beside it on the right, two short lines under it
		// (they end well before the beside text starts), then the body, out of their reach.
		const ops = [
			`q 147 0 0 147 29 ${H - 182} cm /Im1 Do Q`,
			line(354, 126, 'Lorem ipsum dolor'),
			line(354, 167, 'Sit amet, 12 consectetur 2026'),
			line(71, 194, 'Ref.: 123456 - Lorem ipsum'),
			line(71, 207, 'Ref.:'),
		];
		for (let top = 290, n = 1; top <= 700; top += 14, n++)
			ops.push(
				line(71, top, `Body line ${n} of lorem ipsum dolor sit amet, consectetur adipiscing elit.`),
			);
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
		expect(image?.anchored).toBe(true);
	});

	it('anchors a logo when a centred title under it crosses the gap to the text beside it', async () => {
		const H = 842;
		const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
		const line = (x: number, top: number, text: string, size = 11) =>
			`BT /F1 ${size} Tf ${x} ${H - top} Td (${text}) Tj ET`;
		// The title's words reach the beside text's left edge: a next column seems to go on under
		// the logo's rows, but the title crosses the gap, so there is no gutter.
		const ops = [
			`q 147 0 0 147 29 ${H - 182} cm /Im1 Do Q`,
			line(354, 126, 'Lorem ipsum dolor'),
			line(354, 167, 'Sit amet, 12 consectetur 2026'),
			line(71, 194, 'Ref.: 123456 - Lorem ipsum'),
			line(71, 207, 'Ref.:'),
			line(199, 249, 'Lorem ipsum dolor sit', 14),
			line(368, 249, '1234', 14),
		];
		for (let top = 290, n = 1; top <= 700; top += 14, n++)
			ops.push(
				line(71, top, `Body line ${n} of lorem ipsum dolor sit amet, consectetur adipiscing elit.`),
			);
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
		expect(runs.find((r) => r.image)?.image?.anchored).toBe(true);
	});
});

describe('PDF import logo beside text, with a line under it that is not a column', () => {
	const H = 842;
	const page = (ops: string[]) =>
		buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]),
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', ops.join('\n')),
		]);
	const line = (x: number, top: number, text: string, size = 11) =>
		`BT /F1 ${size} Tf ${x} ${H - top} Td (${text}) Tj ET`;
	const body: string[] = [];
	for (let top = 290, n = 1; top <= 700; top += 14, n++)
		body.push(
			line(71, top, `Body line ${n} of lorem ipsum dolor sit amet, consectetur adipiscing elit.`),
		);
	const imageOf = async (ops: string[]) => {
		const { model } = await importPdf(page(ops));
		const runs = model.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
		return runs.find((r) => r.image)?.image;
	};

	it('anchors a logo when the only line past its column under it is a centred title', async () => {
		// The title starts past the ink of the logo's column and ends before the beside text: one
		// line, not a column, so the beside text is not across a gutter.
		const image = await imageOf([
			`q 147 0 0 147 29 ${H - 182} cm /Im1 Do Q`,
			line(354, 126, 'Lorem ipsum dolor'),
			line(354, 167, 'Sit amet, 12 consectetur 2026'),
			line(71, 194, 'Ref.: 123456 - Lorem ipsum'),
			line(71, 207, 'Ref.:'),
			line(247, 249, 'LOREM IPSUM', 14),
			...body,
		]);
		expect(image?.anchored).toBe(true);
	});

	it('anchors a logo beside a right-aligned block of lines that runs on under its rows', async () => {
		// Right-aligned lines end on one edge and start on ragged ones: not a column of text.
		const right = (top: number, text: string, width: number) => line(520 - width, top, text);
		const image = await imageOf([
			`q 109 0 0 74 53 ${H - 109} cm /Im1 Do Q`,
			right(45, 'Lorem ipsum', 40),
			right(84, 'Dolor sit amet', 60),
			right(108, 'Consectetur adipiscing', 100),
			right(119, 'Sed do eiusmod tempor', 131),
			right(130, 'Ut labore', 37),
			right(141, 'Et dolore magna', 49),
			line(71, 164, 'Lorem ipsum dolor sit'),
			...body,
		]);
		expect(image?.anchored).toBe(true);
	});
});

describe('PDF import picture in a column, beside ragged or indented text', () => {
	const H = 842;
	const twoColumnPage = (ops: string[]) =>
		buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]),
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', ops.join('\n')),
		]);
	const line = (x: number, top: number, text: string) =>
		`BT /F1 11 Tf ${x} ${H - top} Td (${text}) Tj ET`;
	const imageOf = async (pdf: Uint8Array) => {
		const { model } = await importPdf(pdf);
		const runs = model.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
		return runs.find((r) => r.image)?.image;
	};

	it('keeps a picture of the right column in the flow beside ragged lines of the left column', async () => {
		const ops: string[] = [];
		// Two columns (71 to 280 and 316 to 525); the picture fills the second between its lines,
		// and the left column's lines beside it end short, well before the longer lines around them.
		for (let top = 100, n = 1; top <= 600; top += 14, n++) {
			const beside = top >= 300 && top <= 420;
			ops.push(
				line(
					71,
					top,
					beside && n % 2 ? `Short line ${n}` : `Column text line number ${n} goes on here`,
				),
			);
			if (!beside) ops.push(line(316, top, `Column text line number ${n} goes on here`));
		}
		ops.push(`q 200 0 0 90 316 ${H - 400} cm /Im1 Do Q`);
		const image = await imageOf(twoColumnPage(ops));
		expect(image).toBeDefined();
		expect(image?.anchored).toBeFalsy();
	});

	it('keeps a picture of the left column in the flow beside an indented line of the next column', async () => {
		const ops: string[] = [];
		// The next column starts a paragraph beside the picture: its first line is indented.
		for (let top = 100, n = 1; top <= 600; top += 14, n++) {
			if (top < 300 || top > 420)
				ops.push(line(71, top, `Column text line number ${n} goes on here`));
			ops.push(
				line(
					top === 338 ? 340 : 316,
					top,
					top === 338 ? `Indented line ${n}` : `Column text line ${n}`,
				),
			);
		}
		ops.push(`q 200 0 0 90 71 ${H - 400} cm /Im1 Do Q`);
		const image = await imageOf(twoColumnPage(ops));
		expect(image).toBeDefined();
		expect(image?.anchored).toBeFalsy();
	});
});
