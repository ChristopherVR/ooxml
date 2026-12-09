import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { SectionProperties } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, p } from '../test-support/compare-docs';
import { twips } from '../units';
import { compareDocuments } from './compare';

type Grid = NonNullable<SectionProperties['documentGrid']>;

const lines: Grid = { type: 'lines', linePitchTwips: twips(468) };
const spacing: Grid = { type: 'linesAndChars', linePitchTwips: twips(684), charSpace: 40960 };

async function documentWithGrid(grid?: Grid) {
	const zip = await JSZip.loadAsync(await docx(p('Grid control')));
	const xml = await zip.file('word/document.xml')!.async('string');
	const element = grid
		? `<w:docGrid w:type="${grid.type}" w:linePitch="${grid.linePitchTwips}"${grid.charSpace === undefined ? '' : ` w:charSpace="${grid.charSpace}"`}/>`
		: '';
	zip.file(
		'word/document.xml',
		xml.replace('<w:sectPr/>', `<w:sectPr><w:pgMar w:top="960"/>${element}</w:sectPr>`),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

it.each([
	[lines, spacing],
	[spacing, lines],
])('reopens either selected explicit document-grid setting', async (original, revised) => {
	const originalBytes = await documentWithGrid(original);
	const revisedBytes = await documentWithGrid(revised);
	const originalSection = (await loadDocx(originalBytes)).model.sections?.[0];
	const revisedSection = (await loadDocx(revisedBytes)).model.sections?.[0];
	const result = await compareDocuments(originalBytes, revisedBytes, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('sections');
	expect(listRevisions(result.model)).toEqual([expect.objectContaining({ kind: 'sectionChange' })]);
	const zipped = await JSZip.loadAsync(result.bytes);
	const xml = await zipped.file('word/document.xml')!.async('string');
	const snapshot = xml.match(/<w:sectPrChange[^>]*>([\s\S]*?)<\/w:sectPrChange>/)?.[1];
	expect(snapshot?.match(/<w:docGrid\b/g)).toHaveLength(1);
	expect(snapshot).toContain(`w:type="${original.type}"`);
	expect(snapshot).toContain(`w:linePitch="${original.linePitchTwips}"`);
	if (original.charSpace !== undefined)
		expect(snapshot).toContain(`w:charSpace="${original.charSpace}"`);
	for (const [resolve, expected] of [
		[acceptAllRevisions, revisedSection],
		[rejectAllRevisions, originalSection],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const resolved = await loadDocx(await loaded.save(resolve(loaded.model)));
		const section = resolved.model.sections?.[0];
		expect(section?.documentGrid).toEqual(expected?.documentGrid);
		expect(section?.documentLineGrid).toEqual(expected?.documentLineGrid);
		expect(section?.marginTopTwips).toBe(960);
		expect(listRevisions(resolved.model)).toEqual([]);
	}
});

it('still reports an omitted comparison when an absent original grid is not reversible', async () => {
	const result = await compareDocuments(
		await documentWithGrid(),
		await documentWithGrid(lines),
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).toContain('sections');
	expect(result.model.sections?.[0]?.documentGrid).toEqual(lines);
	expect(listRevisions(result.model)).toEqual([]);
});
