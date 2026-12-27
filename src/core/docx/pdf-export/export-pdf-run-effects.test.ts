import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import type { WordArtGradient } from '../../drawingml/word-art';
import { outlineTrueType } from '../../text/truetype/test-support/outline-font';
import { createDocument, type InlineImage, type TextRun } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { exportDocxPdf } from './export-pdf';

const measurer = createFakeMeasurer();
const fonts = [{ family: 'Arial', data: outlineTrueType() }];
const srgb = (value: string) => ({ kind: 'srgb' as const, value, transforms: [] });
const gradient: WordArtGradient = {
	end: '0000FF',
	angle: 0,
	stops: [
		{ position: 0, color: srgb('FF0000') },
		{ position: 100000, color: srgb('0000FF') },
	],
};
const letters = (look: Partial<TextRun>): TextRun => ({
	...{ text: 'ABBA', fontFamily: 'Arial', fontSize: 24, color: '#112233' },
	...look,
});

async function contentOf(run: TextRun, withFonts = true) {
	const model = {
		...createDocument(),
		blocks: [{ type: 'paragraph' as const, id: 'p', runs: [run] }],
	};
	const { bytes, report } = await exportDocxPdf(model, { measurer, ...(withFonts && { fonts }) });
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (/\/Subtype \/Image/.test(match[1]!) || /\/Length1/.test(match[1]!)) continue;
		if (/\/Filter \/FlateDecode/.test(match[1]!))
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return { raw, report, content: streams.join('\n') };
}

/** WordArt as Word saves it: a text box whose letters have the look, with a transform. */
const bent = (run: TextRun, preset: string): TextRun => ({
	text: '',
	image: {
		...{ relId: '', partName: '', contentType: '', widthPx: 240, heightPx: 96 },
		unsupported: 'Text box',
		shape: { preset: 'rect', fill: { kind: 'none' } },
		textBoxContent: {
			blocks: [{ type: 'paragraph', id: 'box', runs: [run] }],
			textWarp: { preset, guides: [] },
		},
	} as InlineImage,
});

describe('Word text effects in a PDF', () => {
	it('fills letters with a gradient through their own clip', async () => {
		const { content } = await contentOf(letters({ textFill: { custom: true, gradient } }));
		expect(content).toMatch(/7 Tr[^]*?\/Sh\d+ sh/);
	});

	it('draws the outline over the letters, which are read once', async () => {
		const { content } = await contentOf(
			letters({ textOutline: { widthEmu: 19050, color: { srgb: '00ff00' } } }),
		);
		expect(content).toMatch(/0 1 0 RG\n2 w [^]*?\/ActualText[^]*?1 Tr/);
		expect(content.indexOf('ActualText')).toBeGreaterThan(content.indexOf('BT'));
	});

	it('keeps the transparency of a fill, and blurs a shadow beneath', async () => {
		const clear = await contentOf(
			letters({ textFill: { color: { srgb: 'ff0000', alpha: 40000 } } }),
		);
		expect(clear.raw).toMatch(/\/ca 0\.6\b/);
		const shadowed = await contentOf(
			letters({
				textShadow: { blurRad: 63500, dist: 38100, dir: 2700000, color: { srgb: '808080' } },
			}),
		);
		expect(shadowed.content.indexOf(' Do')).toBeGreaterThan(-1);
		expect(shadowed.content.indexOf(' Do')).toBeLessThan(shadowed.content.lastIndexOf('BT'));
	});

	it('says that a reflection was left out', async () => {
		const reflection = { blurRad: 6350, dist: 0, endPos: 35000, sy: -100000 };
		const { report } = await contentOf(letters({ textReflection: reflection }));
		expect(report.notes).toContain('Reflections of text were left out.');
		const warped = await contentOf(bent(letters({ textReflection: reflection }), 'textWave1'));
		expect(warped.report.notes).toContain('Reflections of text were left out.');
		expect((await contentOf(letters({}))).report.notes).toEqual([]);
	});

	it('writes letters of their own colour as before', async () => {
		const plain = await contentOf(letters({}));
		const same = await contentOf(letters({ textFill: { color: { srgb: '112233' } } }));
		expect(same.content).toBe(plain.content);
	});

	it('bends the letters of WordArt made in Word with their gradient, once', async () => {
		const look = letters({ textFill: { custom: true, gradient } });
		const { content } = await contentOf(bent(look, 'textWave1'));
		expect(content).toMatch(/ c\n[^]*?W n\n[^]*?\/Sh\d+ sh/);
		expect(content.match(/\/Sh\d+ sh/g)).toHaveLength(1);
		expect(content).toContain('3 Tr');
		expect(content).not.toContain('7 Tr');
		const standard = await contentOf(bent(look, 'textWave1'), false);
		expect(standard.content.match(/\/Sh\d+ sh/g)!.length).toBeGreaterThan(1);
	});
});
