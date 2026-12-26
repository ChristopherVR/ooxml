// Right-to-left cell text on paper. The letters are drawn from the right, each in its own glyph.
// Order and side are those in the PDFs Excel 16 exports of such cells.
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { putCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { Alignment, RichTextRun } from '../model';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf } from './index';

const LETTERS = [...'אבab12 .,()'].map((char, index): [number, number] => [
	char.codePointAt(0)!,
	index + 1,
]);
const fonts = [{ family: 'Calibri', data: syntheticTrueType(LETTERS) }];
const LEFT = 0.7 * 72;

interface Setting {
	alignment?: Alignment;
	rich?: RichTextRun[];
	width?: number;
	rightToLeft?: boolean;
}

/** What the page shows of the text of B1, line by line from left to right, and where. */
async function printed(text: string, { alignment, rich, width = 20, rightToLeft }: Setting = {}) {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	if (rightToLeft) sheet.view.rightToLeft = true;
	const edit = createEditSession(workbook);
	const at = { row: 0, col: 1 };
	edit.setColumnWidth(0, [0, 1, 2, 3], width);
	if (rich) putCell(sheet, 0, 1, { value: rich.map((run) => run.text).join(''), richText: rich });
	else edit.setCellInput(0, 0, 1, text);
	if (alignment) edit.applyStyle(0, [{ start: at, end: at }], { alignment });
	const { bytes } = await exportXlsxPdf(workbook, { fonts });
	const { spans } = await (await openPdf(bytes)).page(0);
	const rows = new Map<number, typeof spans>();
	for (const span of spans)
		rows.set(Math.round(span.y), [...(rows.get(Math.round(span.y)) ?? []), span]);
	const lines = [...rows.entries()]
		.sort(([a], [b]) => a - b)
		.map(([, row]) => {
			const ordered = row.sort((a, b) => a.x - b.x);
			const last = ordered.at(-1)!;
			return {
				text: ordered.map((span) => span.text).join(''),
				from: ordered[0]!.x,
				to: last.x + last.width,
			};
		});
	return lines;
}

it('draws the letters from the right and aligns the text to that side', async () => {
	const [plain] = await printed('ab');
	const [line] = await printed('אב ab');
	expect(line!.text).toBe('ab בא');
	const column = plain!.from - 3 * 0.75 - LEFT;
	expect(line!.to).toBeCloseTo(LEFT + 2 * column - 3 * 0.75, 0);
	const [set] = await printed('אב ab', { alignment: { readingOrder: 1 } });
	expect(set!.text).toBe('בא ab');
	// The reading order changes the order of the text, not its side.
	expect(set!.to).toBeCloseTo(line!.to, 1);
	const [latin] = await printed('ab', { alignment: { readingOrder: 2 } });
	expect(latin!.from).toBeCloseTo(plain!.from, 1);
	const [sheet] = await printed('אב ab', { rightToLeft: true });
	expect(sheet!.text).toBe('ab בא');
});

it('orders numbers and mirrors brackets inside the text', async () => {
	expect((await printed('אב (12)'))[0]!.text).toBe('(12) בא');
	expect((await printed('ab.', { alignment: { readingOrder: 2 } }))[0]!.text).toBe('.ab');
	expect((await printed('-12', { alignment: { readingOrder: 2 } }))[0]!.text).toBe('12-');
	expect((await printed('-12'))[0]!.text).toBe('-12');
});

it('breaks wrapped text in reading order', async () => {
	const lines = await printed('אב '.repeat(12) + 'ab', { alignment: { wrapText: true } });
	expect(lines.length).toBeGreaterThan(1);
	expect(lines[0]!.text).toMatch(/בא$/);
	expect(lines.at(-1)!.text).toMatch(/^ab/);
	for (const line of lines) expect(line.to).toBeCloseTo(lines[0]!.to, 0);
});

it('orders the runs of rich text', async () => {
	const rich = [
		{ text: 'אב ', font: { name: 'Calibri', size: 11, bold: true } },
		{ text: 'ab ', font: { name: 'Calibri', size: 14 } },
		{ text: 'בב', font: { name: 'Calibri', size: 11 } },
	];
	const [line] = await printed('', { rich });
	expect(line!.text).toBe('בב ab בא');
	const lines = await printed('', { rich, width: 5, alignment: { wrapText: true } });
	expect(lines[0]!.text.trim()).toMatch(/בא$/);
	expect(lines.at(-1)!.text.trim()).toMatch(/^בב/);
});
