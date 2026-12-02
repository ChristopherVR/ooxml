import { createHash } from 'node:crypto';
import { readFile, writeFile } from 'node:fs/promises';

import { PptxHandler } from '../../src/core/pptx/core/PptxHandler';
import { exportPptxPdf } from '../../src/core/pptx/pdf-export';
import { readFonts } from '../corpus/fonts';

const [input, output, sha256, fontManifest] = process.argv.slice(2);
if (!input || !output || !sha256 || !/^[a-f0-9]{64}$/.test(sha256)) {
	throw new Error('Usage: bun render.ts INPUT.pptx OUTPUT.pdf SHA256 [FONT_MANIFEST.json]');
}

const bytes = await readFile(input);
if (createHash('sha256').update(bytes).digest('hex') !== sha256) {
	throw new Error('The PPTX differs from its pinned digest.');
}

const handler = new PptxHandler();
try {
	const deck = await handler.load(Uint8Array.from(bytes).buffer);
	const pdf = await exportPptxPdf(deck, {
		fonts: fontManifest ? await readFonts(fontManifest) : [],
		loadImage: (path) => handler.getMediaArrayBuffer(path),
		now: new Date('2026-01-01T00:00:00Z'),
	});
	await writeFile(output, pdf.bytes);
	console.log(JSON.stringify(pdf.report));
} finally {
	handler.dispose();
}
