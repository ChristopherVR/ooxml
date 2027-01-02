import { describe, expect, it } from 'vitest';
import { convertLatexToOmml } from './latex-to-omml';
import { latexToOmmlXml } from './latex-to-omml-xml';
import { convertOmmlToLatex } from './omml-to-latex';
import { convertOmmlToMathMl } from './omml-to-mathml';
import { ommlToFileTree } from './omml-file-tree';
import { ommlToXml } from './omml-to-xml';

describe('latexToOmmlXml schema order', () => {
	it('writes run properties before the text and a hidden degree for a square root', () => {
		const xml = latexToOmmlXml(String.raw`\sqrt{x} + \text{ab} + \sin x + \sqrt[3]{y}`, false);
		// CT_R: m:rPr precedes m:t.
		expect(xml).toContain('<m:r><m:rPr><m:nor m:val="1"/></m:rPr><m:t>ab</m:t></m:r>');
		expect(xml).toContain('<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>sin</m:t></m:r>');
		expect(xml).not.toMatch(/<\/m:t><m:rPr>/);
		// CT_Rad: m:radPr, then m:deg (empty when hidden, as Word writes it), then m:e.
		expect(xml).toContain(
			'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>',
		);
		expect(xml).toContain('<m:rad><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e>');
		expect(xml).not.toContain('</m:radPr><m:e>');
	});
});

describe('ommlToFileTree', () => {
	const latex = String.raw`\begin{pmatrix}a&b\\c&d\end{pmatrix}+\sum\limits_{i=0}^{n}{i}+\left.\frac{a}{b}\right|_{0}+\hat{x}+\sqrt{x}`;

	it('has the names and the order of a file, and leaves the tree as it is', () => {
		const tree = convertLatexToOmml(latex);
		const before = JSON.stringify(tree);
		const file = ommlToFileTree(tree);
		expect(JSON.stringify(tree)).toBe(before);
		expect(JSON.stringify(file)).not.toMatch(/"@_(?!m:)/u);
		expect(ommlToXml(file)).toBe(ommlToXml(tree));
		// A second time changes nothing.
		expect(ommlToFileTree(file)).toEqual(file);
	});

	it('reads like the tree that was converted', () => {
		const tree = convertLatexToOmml(latex);
		const file = ommlToFileTree(tree);
		expect(convertOmmlToLatex(file)).toBe(convertOmmlToLatex(tree));
		expect(convertOmmlToMathMl(file)).toBe(convertOmmlToMathMl(tree));
	});

	it('leaves DrawingML alone and keeps the spaces of a text', () => {
		const look = { '@_sz': '4000', 'a:solidFill': { 'a:srgbClr': { '@_val': 'FF0000' } } };
		const run = { 'm:t': ' a ', 'a:rPr': look, 'm:rPr': { 'm:nor': {} } };
		const file = ommlToFileTree({ 'm:oMath': { 'm:r': run } });
		expect(file).toEqual({
			'm:oMath': {
				'm:r': {
					'm:rPr': { 'm:nor': {} },
					'a:rPr': look,
					'm:t': { '@_xml:space': 'preserve', '#text': ' a ' },
				},
			},
		});
		expect(Object.keys((file['m:oMath'] as Record<string, object>)['m:r']!)).toEqual([
			'm:rPr',
			'a:rPr',
			'm:t',
		]);
	});
});
