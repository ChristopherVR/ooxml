// Excel prints text that overflows past the last used column: the printed range widens to the
// columns it runs into, and the part past a page edge prints on the next page, in a print area
// too. Page counts and the pages the note prints on are those of Excel's native PDF export of
// the same packages.
import { openPdf } from '../../pdf';
import { loadXlsx } from '../read';
import { miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';

const NOTE =
	'This closing note is long enough to run past the last used column and over the edge of the page';

const text = (ref: string, value = ref) =>
	`<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;

interface NoteSheet {
	rows?: number;
	noteCol?: string;
	note?: string;
	/** A cell of row 1 past column D, which widens the used range. */
	extraCol?: string;
	/** The markup of a cell in column E of the note's row. */
	besideNote?: string;
	/** The first and last column (0-based) of a print area over every row. */
	printArea?: [number, number];
}

/** `rows` rows of A to D, which fill a portrait A4 page across, then a note in `noteCol`. */
async function exportNote({
	rows = 60,
	noteCol = 'D',
	note = NOTE,
	extraCol,
	besideNote = '',
	printArea,
}: NoteSheet = {}) {
	const body = Array.from({ length: rows }, (_, i) => {
		const cells = ['A', 'B', 'C', 'D'].map((c) => text(`${c}${i + 1}`)).join('');
		const extra = i === 0 && extraCol ? text(`${extraCol}1`) : '';
		return `<row r="${i + 1}">${cells}${extra}</row>`;
	});
	const beside = besideNote.replace('REF', `E${rows + 1}`);
	body.push(`<row r="${rows + 1}">${text(`${noteCol}${rows + 1}`, note)}${beside}</row>`);
	const xml = ws(
		body.join(''),
		'<cols><col min="1" max="3" width="25" customWidth="1"/><col min="4" max="4" width="10" customWidth="1"/></cols>',
		'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	const workbook = await loadXlsx(await miniPackage({ sheets: [{ name: 'Sheet1', xml }] }));
	if (printArea)
		workbook.sheets[0]!.pageSetup = {
			...workbook.sheets[0]!.pageSetup,
			printArea: { start: { row: 0, col: printArea[0] }, end: { row: rows, col: printArea[1] } },
		};
	const { bytes, report } = await exportXlsxPdf(workbook);
	const pdf = await openPdf(bytes);
	const texts: string[] = [];
	for (let index = 0; index < pdf.pageCount; index++)
		texts.push((await pdf.page(index)).spans.map((span) => span.text).join(' '));
	return { pages: report.pages, texts };
}

describe('text that overflows past the last used column', () => {
	it('adds the pages the text runs across and continues it on them', async () => {
		const { pages, texts } = await exportNote();
		expect(pages).toBe(4);
		expect(texts[2]).toBe('');
		expect(texts[3]).toContain('closing note');
	});

	it('prints a last page that only the overflowing text reaches', async () => {
		const { pages, texts } = await exportNote({ extraCol: 'H' });
		expect(pages).toBe(4);
		expect(texts[2]).toBe('H1');
		expect(texts[3]).toContain('closing note');
	});

	it('stops the text at a cell holding an empty string, not at a cell without a value', async () => {
		const empty = await exportNote({
			besideNote: '<c r="REF" t="inlineStr"><is><t></t></is></c>',
		});
		expect(empty.texts.slice(2).join(' ')).not.toContain('closing note');
		const styled = await exportNote({ besideNote: '<c r="REF"/>' });
		expect(styled.pages).toBe(4);
		expect(styled.texts[3]).toContain('closing note');
	});

	it('adds the column pages of a one-page sheet', async () => {
		expect((await exportNote({ rows: 10 })).pages).toBe(2);
	});

	it('keeps the range when the text fits', async () => {
		expect((await exportNote({ note: 'Short note' })).pages).toBe(2);
		expect((await exportNote({ noteCol: 'A' })).pages).toBe(2);
	});

	it('keeps a print area, and continues the text across its page edges', async () => {
		const tight = await exportNote({ printArea: [0, 3] });
		expect(tight.pages).toBe(2);
		const wide = await exportNote({ printArea: [0, 7] });
		expect(wide.pages).toBe(4);
		expect(wide.texts[2]).toBe('');
		expect(wide.texts[3]).toContain('closing note');
	});

	it('continues into a print area the text of a cell left of it', async () => {
		const { pages, texts } = await exportNote({ noteCol: 'A', printArea: [1, 3] });
		expect(pages).toBe(2);
		expect(texts[1]).toContain('closing note');
	});
});
