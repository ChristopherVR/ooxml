// A run with w:hint="eastAsia" draws general punctuation and symbols in its East Asian font (R-hint-ea,
// M-74: a Calibri check box run without an East Asian font is drawn by Word in MS Mincho).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import { scriptLayoutRuns } from './script-fonts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string, fonts: string) =>
	`<w:r><w:rPr><w:rFonts ${fonts}/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

async function fragments(runs: string): Promise<string[]> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p>${runs}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const measurer: TextMeasurer = {
		widthOf: (text, font) => text.length * font.sizePx * 0.5,
		lineHeightOf: (font) => font.sizePx * 1.2,
		ascentOf: (font) => font.sizePx,
	};
	const block = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0] as unknown as {
		lines: { fragments: { text?: string; fontFamily?: string }[] }[];
	};
	return block.lines[0]!.fragments.filter((fragment) => fragment.text?.trim()).map(
		(fragment) => `${fragment.text!.trim()}|${fragment.fontFamily}`,
	);
}

describe('w:hint="eastAsia"', () => {
	it('draws symbols and punctuation in MS Mincho when the run names no East Asian font', async () => {
		const hint = 'w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:hint="eastAsia"';
		expect(await fragments(run('☐', hint) + run(' Hxé', hint) + run('—€', hint))).toEqual([
			'☐|MS Mincho',
			'Hxé|Calibri',
			'—|MS Mincho',
			'€|MS Mincho',
		]);
	});

	it("takes the run's East Asian font when it names one", async () => {
		expect(
			await fragments(
				run('☐', 'w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="MS Gothic" w:hint="eastAsia"'),
			),
		).toEqual(['☐|MS Gothic']);
	});

	it("reads a theme's localized East Asian font name as Word does", () => {
		const theme = { fonts: { minor: { latin: 'Cambria', eastAsia: '宋体' } } };
		const [box] = scriptLayoutRuns(
			{ text: '☐', fontFamily: 'Calibri' },
			{ fontHint: 'eastAsia', fontTheme: { eastAsia: 'minor' } },
			theme as never,
		);
		expect(box?.fontFamily).toBe('SimSun');
	});

	it('leaves a run without the hint to its own font slots', async () => {
		expect(await fragments(run('—', 'w:ascii="Calibri" w:hAnsi="Calibri"'))).toEqual(['—|Calibri']);
	});
});
