import { describe, expect, it } from 'vitest';
import { chartTextBodyFromXml } from '../write-shape';
import { chartPointLabelWithText } from './point-label-text';

describe('editable chart point label line boundaries', () => {
	const rich = chartTextBodyFromXml(
		'<a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>' +
			'<a:r><a:rPr b="1"/><a:t>Old</a:t></a:r><a:br/>' +
			'<a:r><a:t>label</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>' +
			'<a:p><a:r><a:t>second paragraph</a:t></a:r></a:p>',
	);
	const original = { rich, text: rich.text };

	it('keeps untouched authored text and attributes', () => {
		expect(chartPointLabelWithText(original, rich.text)).toBe(original);
	});

	it('writes an in-paragraph soft break without stale content', () => {
		const body = chartPointLabelWithText(original, ' Alpha\vBeta ').rich!;
		expect(body.text).toBe(' Alpha\nBeta ');
		expect(body.paragraphs).toHaveLength(1);
		expect(body.paragraphs[0]?.runs).toMatchObject([
			{ text: ' Alpha', bold: true },
			{ text: '\n', bold: true },
			{ text: 'Beta ', bold: true },
		]);
		expect(body.sourceXml).toContain('<a:br>');
		expect(body.sourceXml).not.toContain('second paragraph');
		expect(body.anchor).toBe('ctr');
	});

	it('keeps an empty paragraph and drops breaks from a single-line replacement', () => {
		const multiline = chartPointLabelWithText(original, 'Alpha\r\n\r\nBeta').rich!;
		expect(multiline.paragraphs.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
			'Alpha',
			'',
			'Beta',
		]);
		const plain = chartPointLabelWithText(original, 'New').rich!;
		expect(plain.text).toBe('New');
		expect(plain.paragraphs).toHaveLength(1);
		expect(plain.sourceXml).not.toContain('<a:br');
	});
});
