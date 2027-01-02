import { describe, expect, it } from 'vitest';
import { rtfBody } from './rtf-body';
import { printHtml, span } from './test-support/pdf-print';

const read = (body: string) => {
	const { html, text } = rtfBody(
		Uint8Array.from(`{${String.raw`\rtf1\ansi{\colortbl;\red255\green0\blue0;}`}${body}}`, (char) =>
			char.charCodeAt(0),
		),
	);
	return { html: html!, text };
};
/** A row of a nested table as Word writes it: its text, then its format. */
const nested = (cells: string, format: string, depth = 2) =>
	String.raw`\pard\intbl\itap${depth} ${cells}{\*\nesttableprops\trowd${format}\nestrow}{\nonesttables\par}`;
const plain = (html: string) => html.replace(/<p[^>]*>|<\/p>|\n/g, '');

describe('tables within the cells of an RTF table', () => {
	it('keep their columns, in the place they have in the cell', async () => {
		const { html, text } = read(
			String.raw`\trowd\cellx6000\cellx9000\pard\intbl Intro\par` +
				nested(String.raw`Item\nestcell Price\nestcell`, String.raw`\cellx3000\cellx4500`) +
				nested(String.raw`Tea\nestcell 4\nestcell`, String.raw`\cellx3000\cellx4500`) +
				String.raw`\pard\intbl Outro\cell Right\cell\row\pard After\par`,
		);
		expect(plain(html)).toBe(
			'<table><tr><td style="width:300pt">Intro<table>' +
				'<tr><td style="width:150pt">Item</td><td style="width:75pt">Price</td></tr>' +
				'<tr><td style="width:150pt">Tea</td><td style="width:75pt">4</td></tr>' +
				'</table>Outro</td><td style="width:150pt">Right</td></tr></table>After',
		);
		expect(text).toBe('Intro\nItem\tPrice\t\nTea\t4\t\nOutro\tRight\t\nAfter');
		const { page } = await printHtml(html, { header: false });
		expect(span(page, 'Price').x - span(page, 'Item').x).toBeGreaterThan(140);
		expect(span(page, '4').x).toBeCloseTo(span(page, 'Price').x, 0);
		expect(span(page, 'Tea').y).toBeGreaterThan(span(page, 'Item').y);
	});

	it('keep their borders, shading and merged cells', () => {
		const { html } = read(
			String.raw`\trowd\cellx9000` +
				nested(
					String.raw`Wide\nestcell\nestcell`,
					String.raw`\clmgf\clcbpat1\clbrdrt\brdrs\brdrw20\cellx3000\clmrg\cellx4500`,
				) +
				nested(String.raw`Tall\nestcell a\nestcell`, String.raw`\clvmgf\cellx3000\cellx4500`) +
				nested(String.raw`\nestcell b\nestcell`, String.raw`\clvmrg\cellx3000\cellx4500`) +
				String.raw`\pard\intbl\cell\row`,
		);
		expect(html).toContain(
			'<td colspan="2" style="width:225pt;background-color:#ff0000;border-top:1pt solid #000000">',
		);
		expect(html).toMatch(/<td rowspan="2"[^>]*><p[^>]*>Tall/);
		expect(html.match(/<td/g)).toHaveLength(5);
	});

	it('nest in each other, and end with the cell that holds them', () => {
		const { html } = read(
			String.raw`\trowd\cellx9000\pard\intbl One\par\pard\intbl\itap2 Two\par` +
				nested(String.raw`Three\nestcell`, String.raw`\cellx2000`, 3) +
				String.raw`\pard\intbl\itap2\nestcell{\*\nesttableprops\trowd\cellx5000\nestrow}` +
				String.raw`\pard\intbl\cell\row\pard Out\par`,
		);
		expect(plain(html)).toBe(
			'<table><tr><td style="width:450pt">One<table><tr><td style="width:250pt">Two' +
				'<table><tr><td style="width:100pt">Three</td></tr></table>' +
				'</td></tr></table></td></tr></table>Out',
		);
	});

	it('keep their text when the row, its format or the outer table is missing', () => {
		expect(plain(read(String.raw`\pard\itap2 a\nestcell b`).html)).toBe(
			'<table><tr><td>a</td></tr></table>b',
		);
		expect(plain(read(String.raw`\trowd\cellx900\itap2 a\cell\row\pard b\par`).html)).toBe(
			'<table><tr><td style="width:45pt">a</td></tr></table>b',
		);
		expect(plain(read(String.raw`\nestrow\itap2 a\nestcell\nestrow\pard b\par`).html)).toBe(
			'<table><tr><td>a</td></tr></table>b',
		);
	});

	it('are bounded in depth, cells and rows', () => {
		let deep = '';
		for (let depth = 2; depth <= 40; depth++) deep += String.raw`\pard\itap${depth} t${depth}\par`;
		const { html } = read(deep);
		expect(html.match(/<table/g)).toHaveLength(7);
		for (const depth of [2, 8, 9, 40]) expect(html).toContain(`>t${depth}<`);

		const wide = read(
			String.raw`\itap2 ${String.raw`x\nestcell `.repeat(200)}{\*\nesttableprops\trowd${String.raw`\cellx100`.repeat(200)}\nestrow}`,
		).html;
		expect(wide.match(/<td/g)).toHaveLength(64);
		expect(wide.match(/>x</g), 'no text is lost').toHaveLength(200);

		const started = Date.now();
		const rows = read(
			String.raw`\trowd\cellx900 ${nested(String.raw`a\nestcell`, String.raw`\cellx5`).repeat(5000)}\pard\intbl\cell\row`,
		).html;
		expect(rows.match(/>a</g)).toHaveLength(5000);
		expect(Date.now() - started).toBeLessThan(10_000);
	});
});
