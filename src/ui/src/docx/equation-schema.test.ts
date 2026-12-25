// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { equationDom } from './equation-schema';

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const fraction = `<m:oMath xmlns:m="${M}"><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>`;

describe('read-only Word equations', () => {
	it('renders inline fractions as native accessible MathML without editable text', async () => {
		const dom = equationDom(fraction, false);
		expect(dom.contentEditable).toBe('false');
		await vi.waitFor(() => expect(dom.querySelector('mfrac')).not.toBeNull());
		expect(dom.querySelector('math')?.namespaceURI).toBe('http://www.w3.org/1998/Math/MathML');
		expect(dom.querySelector('math')?.getAttribute('display')).toBe('inline');
		expect(dom.querySelector('math')?.getAttribute('aria-label')).toContain('frac');
		expect(dom.textContent).toBe('x2');
	});

	it('renders display equation paragraphs with block MathML', async () => {
		const dom = equationDom(`<m:oMathPara xmlns:m="${M}">${fraction}</m:oMathPara>`, true);
		expect(dom.classList.contains('dve-equation-display')).toBe(true);
		await vi.waitFor(() =>
			expect(dom.querySelector('math')?.getAttribute('display')).toBe('block'),
		);
		expect(dom.querySelector('mfrac')).not.toBeNull();
	});

	it.each(['<broken>', `<m:oMath xmlns:m="${M}"><m:unsupported/></m:oMath>`])(
		'reports unavailable rendering accessibly without exposing source markup: %s',
		async (omml) => {
			const dom = equationDom(omml, false);
			await vi.waitFor(() => expect(dom.textContent).toBe('Equation preview unavailable'));
			expect(dom.getAttribute('role')).toBe('math');
			expect(dom.getAttribute('aria-label')).toContain('source is preserved');
			expect(dom.querySelector('math')).toBeNull();
		},
	);

	it('shows empty arguments and a new, empty equation as placeholders', async () => {
		const empty = equationDom(`<m:oMathPara xmlns:m="${M}"><m:oMath/></m:oMathPara>`, true);
		await vi.waitFor(() => expect(empty.textContent).toBe('⬚'));
		const fraction = equationDom(
			`<m:oMath xmlns:m="${M}"><m:f><m:num/><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>`,
			false,
		);
		await vi.waitFor(() => expect(fraction.querySelector('mfrac')?.textContent).toBe('⬚2'));
	});

	it('keeps equation characters as text rather than HTML', async () => {
		const dom = equationDom(
			`<m:oMath xmlns:m="${M}"><m:r><m:t>&lt;img src=x onerror=alert(1)&gt;</m:t></m:r></m:oMath>`,
			false,
		);
		expect(dom.querySelector('img')).toBeNull();
		await vi.waitFor(() => expect(dom.textContent).toContain('<img'));
	});

	it('renders normal text (m:nor) in the inherited paragraph font or its own w:rFonts', async () => {
		const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const paragraph = document.createElement('p');
		paragraph.style.fontFamily = 'Calibri, sans-serif';
		document.body.append(paragraph);
		const omml = `<m:oMath xmlns:m="${M}" xmlns:w="${W}"><m:r><m:rPr><m:nor/></m:rPr><m:t>if</m:t></m:r><m:r><m:rPr><m:nor/></m:rPr><w:rPr><w:rFonts w:ascii="Georgia"/></w:rPr><m:t>+</m:t></m:r><m:r><m:t>x</m:t></m:r></m:oMath>`;
		const dom = equationDom(omml, false);
		paragraph.append(dom);
		await vi.waitFor(() => expect(dom.querySelector('math')).not.toBeNull());
		expect(dom.style.getPropertyValue('--dve-equation-text-font')).toContain('Calibri');
		const op = dom.querySelector('mo');
		expect(op?.getAttribute('mathvariant')).toBe('normal');
		expect(op?.getAttribute('style')).toContain('Georgia');
		paragraph.remove();
	});
});
