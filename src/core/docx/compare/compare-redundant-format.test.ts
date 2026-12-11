import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { COMPARE_OPTIONS } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const TEXT = 'Le présent accord prend fin.';

/** One paragraph of one run with these run properties, under these styles. */
async function doc(
	rPr: string,
	options: { styles?: string; pPr?: string; table?: string } = {},
): Promise<Uint8Array> {
	const zip = new JSZip();
	const paragraph = `<w:p>${options.pPr ? `<w:pPr>${options.pPr}</w:pPr>` : ''}<w:r>${
		rPr ? `<w:rPr>${rPr}</w:rPr>` : ''
	}<w:t xml:space="preserve">${TEXT}</w:t></w:r></w:p>`;
	const body =
		options.table === undefined
			? paragraph
			: `<w:tbl><w:tblPr>${options.table}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${paragraph}</w:tc></w:tr></w:tbl><w:p/>`;
	zip.file(
		'word/document.xml',
		`<w:document ${W}><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	if (options.styles) zip.file('word/styles.xml', `<w:styles ${W}>${options.styles}</w:styles>`);
	return zip.generateAsync({ type: 'uint8array' });
}

async function formatChanges(
	original: string,
	revised: string,
	options?: Parameters<typeof doc>[1],
): Promise<number> {
	const result = await compareDocuments(
		await doc(original, options),
		await doc(revised, options),
		COMPARE_OPTIONS,
	);
	expect(result.summary.insertions + result.summary.deletions).toBe(0);
	return result.summary.formatChanges;
}

const BOLD_PARAGRAPH_STYLE =
	'<w:style w:type="paragraph" w:styleId="Loud"><w:name w:val="Loud"/><w:rPr><w:b/></w:rPr></w:style>';

describe('compareDocuments: formatting that restates what is in force (#1098)', () => {
	it.each([
		'<w:color w:val="auto"/>',
		'<w:spacing w:val="0"/>',
		'<w:highlight w:val="none"/>',
		'<w:b w:val="0"/>',
		'<w:i w:val="false"/>',
		'<w:bCs w:val="0"/>',
		'<w:strike w:val="0"/>',
		'<w:dstrike w:val="0"/>',
		'<w:caps w:val="0"/>',
		'<w:smallCaps w:val="0"/>',
		'<w:vanish w:val="0"/>',
		'<w:u w:val="none"/>',
		'<w:vertAlign w:val="baseline"/>',
		'<w:position w:val="0"/>',
		'<w:kern w:val="0"/>',
		'<w:w w:val="100"/>',
		'<w:color w:val="auto"/><w:spacing w:val="0"/><w:highlight w:val="none"/><w:b w:val="0"/>',
	])('does not mark %s against no property, either way', async (rPr) => {
		expect(await formatChanges('', rPr)).toBe(0);
		expect(await formatChanges(rPr, '')).toBe(0);
	});

	it('still marks real formatting changes', async () => {
		expect(await formatChanges('', '<w:b/>')).toBe(1);
		expect(await formatChanges('', '<w:color w:val="FF0000"/>')).toBe(1);
		expect(await formatChanges('', '<w:spacing w:val="20"/>')).toBe(1);
		expect(await formatChanges('', '<w:highlight w:val="yellow"/>')).toBe(1);
		expect(await formatChanges('<w:color w:val="auto"/>', '<w:color w:val="auto"/><w:i/>')).toBe(1);
	});

	it('compares the rest when a redundant property sits beside a real one', async () => {
		expect(await formatChanges('<w:b/>', '<w:b/><w:color w:val="auto"/><w:kern w:val="0"/>')).toBe(
			0,
		);
	});

	it('keeps an explicit off that cancels a bold paragraph style', async () => {
		const options = { styles: BOLD_PARAGRAPH_STYLE, pPr: '<w:pStyle w:val="Loud"/>' };
		expect(await formatChanges('', '<w:b w:val="0"/>', options)).toBe(1);
		// Bold restated under the bold style is no change.
		expect(await formatChanges('', '<w:b/>', options)).toBe(0);
	});

	it('keeps automatic colour that overrides a coloured default', async () => {
		const styles =
			'<w:docDefaults><w:rPrDefault><w:rPr><w:color w:val="1F3864"/></w:rPr></w:rPrDefault></w:docDefaults>';
		expect(await formatChanges('', '<w:color w:val="auto"/>', { styles })).toBe(1);
		expect(await formatChanges('', '<w:color w:val="1F3864"/>', { styles })).toBe(0);
	});

	it('resolves a character style before deciding', async () => {
		const styles =
			'<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>';
		const strong = '<w:rStyle w:val="Strong"/>';
		expect(await formatChanges(strong, `${strong}<w:b/>`, { styles })).toBe(0);
		expect(await formatChanges(strong, `${strong}<w:b w:val="0"/>`, { styles })).toBe(1);
	});

	it('resolves the table style of the cell before deciding', async () => {
		const options = {
			styles:
				'<w:style w:type="table" w:styleId="BoldGrid"><w:name w:val="BoldGrid"/><w:rPr><w:b/></w:rPr></w:style>',
			table: '<w:tblStyle w:val="BoldGrid"/>',
		};
		expect(await formatChanges('', '<w:b w:val="0"/>', options)).toBe(1);
		expect(await formatChanges('', '<w:color w:val="auto"/>', options)).toBe(0);
	});

	it('keeps the run properties the revised document spells out', async () => {
		const result = await compareDocuments(
			await doc(''),
			await doc('<w:color w:val="auto"/>'),
			COMPARE_OPTIONS,
		);
		const run =
			result.model.blocks[0]?.type === 'paragraph' ? result.model.blocks[0].runs[0] : undefined;
		expect(run?.color).toBe('auto');
		expect(run?.formatRevision).toBeUndefined();
	});
});
