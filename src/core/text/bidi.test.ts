import { describe, expect, it } from 'vitest';
import { bidiVisualOrder, resolveBidiFragments, visualBidiText } from './bidi';
import { segmentWithoutIntl } from './graphemes';
import { loadDocx } from '../docx/parse';
import { adaptDocumentModel, createFakeMeasurer, layoutDocument } from '../docx/layout';
import { exportDocxPdf } from '../docx/pdf-export';
import { zipSync } from 'fflate';

function minimalDocx(bodyXml: string): Uint8Array {
	const enc = (s: string) => new TextEncoder().encode(s);
	return zipSync({
		'[Content_Types].xml': enc(
			`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
		),
		'_rels/.rels': enc(
			`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
		),
		'word/document.xml': enc(
			`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}</w:body></w:document>`,
		),
	});
}

describe('bidi visual ordering (#528)', () => {
	it('reorders fragments inside w:bdo rtl override and reverses visual text', () => {
		const resolved = resolveBidiFragments(
			[
				{ text: 'Before ' },
				{ text: 'first', bidiControls: [{ kind: 'bdo', direction: 'rtl' }] },
				{ text: ' ', bidiControls: [{ kind: 'bdo', direction: 'rtl' }] },
				{ text: 'second', bidiControls: [{ kind: 'bdo', direction: 'rtl' }] },
				{ text: ' after' },
			],
			'ltr',
		);
		expect(resolved.map((r) => r.level)).toEqual([0, 1, 1, 1, 0]);
		expect(bidiVisualOrder(resolved.map((r) => r.level))).toEqual([0, 3, 2, 1, 4]);
		expect(visualBidiText('abc(1)', 'rtl', true)).toBe('(1)cba');
		// Adlam, outside the first plane.
		expect(visualBidiText('\u{1e900}\u{1e901}', 'rtl')).toBe('\u{1e901}\u{1e900}');
	});

	it('embeds LTR runs inside an RTL paragraph via w:dir ltr', () => {
		const resolved = resolveBidiFragments(
			[
				{ text: 'مرحبا' },
				{ text: ' ' },
				{ text: 'One', bidiControls: [{ kind: 'dir', direction: 'ltr' }] },
				{ text: ' ', bidiControls: [{ kind: 'dir', direction: 'ltr' }] },
				{ text: 'Two', bidiControls: [{ kind: 'dir', direction: 'ltr' }] },
			],
			'rtl',
		);
		expect(resolved.map((r) => r.level)).toEqual([1, 1, 2, 2, 2]);
		// Visually: "One", " ", "Two" on the left, then " ", then "مرحبا" on the right
		expect(bidiVisualOrder(resolved.map((r) => r.level))).toEqual([2, 3, 4, 1, 0]);
	});

	it('keeps flags, skin tones and joined emoji whole in reversed text', () => {
		const [flag, hand, family] = [
			'\u{1f1ff}\u{1f1e6}',
			'\u{1f44d}\u{1f3fd}',
			'\u{1f468}\u200d\u{1f469}\u200d\u{1f467}',
		];
		expect(visualBidiText(flag, 'rtl')).toBe(flag);
		expect(visualBidiText(`${flag}${hand} ${family}`, 'rtl')).toBe(`${family} ${hand}${flag}`);
		expect(visualBidiText(`e\u0301a`, 'rtl', true)).toBe(`ae\u0301`);
		// The mark of a Hebrew letter stays before it, where it was drawn.
		expect(visualBidiText('\u05d0\u05b8\u05d1', 'rtl')).toBe('\u05d1\u05b8\u05d0');
	});

	it('finds the same text elements without Intl.Segmenter', () => {
		const parts = [
			'\u{1f1ff}\u{1f1e6}',
			'\u{1f44d}\u{1f3fd}',
			'\u{1f468}\u200d\u{1f469}',
			'e\u0301',
			'\n',
			'x',
		];
		expect(segmentWithoutIntl(parts.join('')).map(({ segment }) => segment)).toEqual(parts);
	});

	it('applies w:dir and w:bdo to docx layout fragments and PDF output', async () => {
		const docx = minimalDocx(
			`<w:p>
				<w:r><w:t xml:space="preserve">Before </w:t></w:r>
				<w:bdo w:val="rtl"><w:r><w:t>abc</w:t></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:t>def</w:t></w:r></w:bdo>
				<w:r><w:t xml:space="preserve"> after</w:t></w:r>
			</w:p>`,
		);
		const loaded = await loadDocx(docx);
		const laid = layoutDocument(adaptDocumentModel(loaded.model), createFakeMeasurer());
		const block = laid.pages[0]?.columns[0]?.blocks[0];
		expect(block?.kind).toBe('paragraph');
		if (block?.kind === 'paragraph') {
			const texts = block.lines[0]!.fragments.map((f) => f.text);
			expect(texts).toEqual(['Before', ' ', 'def', ' ', 'abc', ' ', 'after']);
			expect(block.lines[0]!.fragments[2]).toMatchObject({
				bidiDirection: 'rtl',
				bidiOverride: true,
			});
		}
		const { bytes } = await exportDocxPdf(loaded.model);
		const pdfText = new TextDecoder('latin1').decode(bytes);
		expect(pdfText).toContain('%PDF-');
	});
});
