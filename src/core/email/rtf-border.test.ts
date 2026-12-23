import { describe, expect, it } from 'vitest';
import { rtfBody } from './rtf-body';
import { printHtml, span } from './test-support/pdf-print';

const html = (body: string) =>
	rtfBody(
		Uint8Array.from(String.raw`{\rtf1\ansi{\colortbl;\red255\green0\blue0;}${body}}`, (char) =>
			char.charCodeAt(0),
		),
	).html!;

describe('rtfBody: paragraph borders', () => {
	it('puts one frame around paragraphs that share their borders and indents', () => {
		const out = html(
			String.raw`Before\par\pard\sb100\sa200\li720\brdrt\brdrs\brdrw20\brsp20\brdrcf1\brdrb\brdrdb\brdrw15 One\par Two\par\pard After\par`,
		);
		expect(out).toContain(
			'<div style="margin:5pt 0 10pt;margin-left:36pt;border-top:1pt solid #ff0000;padding-top:1pt;border-bottom:0.75pt double #000000">' +
				'<p style="margin:0 0 10pt">One</p><p style="margin:5pt 0 0">Two</p></div>',
		);
		expect(out.match(/<div/g)).toHaveLength(1);
		expect(out).toMatch(/<p style="margin:0 0 0">After<\/p>$/);
	});

	it('reads a box and the line between its paragraphs, and drops them at \\pard', () => {
		const out = html(
			String.raw`\pard\box\brdrdash\brdrw10\brsp80\brdrbtw\brdrs\brdrw5 A\par B\par\pard C\par`,
		);
		expect(out).toContain('border-left:0.5pt dashed #000000;padding-left:4pt');
		expect(out).toContain('<p style="margin:0 0 0;border-top:0.25pt solid #000000">B</p></div>');
		expect(out).toContain('<p style="margin:0 0 0">C</p>');
	});

	it('keeps the alignment and spacing of each paragraph in a frame', () => {
		const out = html(
			String.raw`\pard\qc\sa100\brdrt\brdrs\brdrw20 First\par\ql\sa400 Second\par\pard After\par`,
		);
		expect(out).toContain(
			'<div style="margin:0 0 20pt;border-top:1pt solid #000000">' +
				'<p style="margin:0 0 5pt;text-align:center">First</p><p style="margin:0 0 0">Second</p></div>',
		);
	});

	it('takes a border of no line, or around characters, for no frame', () => {
		const out = html(String.raw`\pard\brdrt\brdrnone A\par\pard {\chbrdr\brdrs\brdrw10 B}\par`);
		expect(out).not.toContain('border');
	});

	it('bounds the width and the room of a hostile border', () => {
		const out = html(String.raw`\pard\brdrt\brdrs\brdrw99999\brsp99999\brdrcf77 A\par`);
		expect(out).toContain('border-top:12.75pt solid #000000;padding-top:31pt');
	});

	it('prints the rule above and below the text', async () => {
		const { page } = await printHtml(
			html(String.raw`\pard\brdrt\brdrs\brdrw20\brdrcf1\brdrb\brdrs\brdrw20\brdrcf1 Ruled\par`),
		);
		const rules = page.rules.filter((rule) => rule.filled && rule.color === '#ff0000');
		const text = span(page, 'Ruled');
		expect(rules).toHaveLength(2);
		expect(rules[0]!.y1).toBeLessThan(text.y);
		expect(rules[1]!.y0).toBeGreaterThanOrEqual(text.y);
	});
});

describe('rtfBody: row borders', () => {
	const ROW = String.raw`\trowd\trbrdrt\brdrs\brdrw30\trbrdrl\brdrs\brdrw30\trbrdrb\brdrs\brdrw30\trbrdrr\brdrs\brdrw30\trbrdrh\brdrdot\brdrw10\trbrdrv\brdrs\brdrw5`;
	const cells = (out: string) =>
		Array.from(out.matchAll(/<td[^>]*style="([^"]*)"/g), (match) => match[1]!);

	it('draws the outer borders around the table and the inner ones between its cells', () => {
		const row = String.raw`${ROW}\cellx1000\cellx2000\pard\intbl a\cell b\cell\row`;
		const [first, , , last] = cells(html(`${row}${row}`));
		expect(first).toBe(
			'width:50pt;border-top:1.5pt solid #000000;border-right:0.25pt solid #000000;' +
				'border-bottom:0.5pt dotted #000000;border-left:1.5pt solid #000000',
		);
		expect(last).toBe(
			'width:50pt;border-top:0.5pt dotted #000000;border-right:1.5pt solid #000000;' +
				'border-bottom:1.5pt solid #000000;border-left:0.25pt solid #000000',
		);
	});

	it('lets a cell keep its own border or none, and a merged cell take the far border', () => {
		const out = html(
			String.raw`${ROW}\clbrdrt\brdrdb\brdrw15\cellx1000\clbrdrl\brdrnone\cellx2000\pard\intbl a\cell b\cell\row` +
				String.raw`${ROW}\clmgf\cellx1000\clmrg\cellx2000\pard\intbl c\cell d\cell\row`,
		);
		const [first, second, merged] = cells(out);
		expect(first).toContain('border-top:0.75pt double #000000');
		expect(second).not.toContain('border-left');
		expect(merged).toContain('border-right:1.5pt solid #000000');
	});

	it('keeps the borders of a paragraph in a cell apart from those of the cell', () => {
		const out = html(
			String.raw`\trowd\clbrdrt\brdrs\brdrw10\cellx1000\pard\intbl\brdrb\brdrs\brdrw20 a\cell\row`,
		);
		expect(out).toContain('<td style="width:50pt;border-top:0.5pt solid #000000"><div');
		expect(out).toContain('border-bottom:1pt solid #000000"><p style="margin:0 0 0">a</p></div>');
	});
});
