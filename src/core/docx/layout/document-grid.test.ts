// @vitest-environment node
import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { twips } from '../units';
import { applyDocumentGrid } from './document-grid';
import { layoutDocumentModel } from './layout';
import { createFakeMeasurer } from './measure';

describe('Word section document grid', () => {
	it('wraps the saved CJK text into the two grid lines produced by LibreOffice', async () => {
		const bytes = await readFile(
			new URL('../pdf-export/__fixtures__/libreoffice/tdf107359-char-pitch.docx', import.meta.url),
		);
		const { model } = await loadDocx(bytes);
		const result = layoutDocumentModel(model, createFakeMeasurer({ charWidthFactor: 1 }));
		const body = result.pages
			.flatMap((page) => page.columns.flatMap((column) => column.blocks))
			.find((block) => block.kind === 'paragraph' && block.lines.some((line) => line.sourceEnd));
		expect(body?.kind).toBe('paragraph');
		if (body?.kind !== 'paragraph') return;
		expect(body.lines.map((line) => line.fragments.map((part) => part.text).join(''))).toEqual([
			'中文輸入中文輸入中文輸入中文輸入中',
			'輸入',
		]);
		expect(body.lines.map(({ heightPx }) => heightPx)).toEqual([24, 24]);
	});

	it('keeps Western text and runs that opt out at their original advances', () => {
		const block = applyDocumentGrid(
			{
				kind: 'paragraph',
				id: 'p',
				snapToGrid: false,
				runs: [
					{ text: '中A', characterSpacingPx: 1 },
					{ text: '文', snapToGrid: false },
				],
			},
			{ type: 'linesAndChars', charSpace: 4096 * 12, linePitchTwips: twips(360) },
		);
		expect(block).toMatchObject({
			runs: [
				{ text: '中', characterSpacingPx: 17 },
				{ text: 'A', characterSpacingPx: 1 },
				{ text: '文', snapToGrid: false },
			],
		});
		expect(block).not.toHaveProperty('gridLinePitchPx');
	});
});
