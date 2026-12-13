import { describe, expect, it } from 'vitest';
import { normalizeStrictMarkup } from './strict-markup';

const STRICT = 'http://purl.oclc.org/ooxml/spreadsheetml/main';
const TRANSITIONAL = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

describe('normalizeStrictMarkup', () => {
	it('maps namespace declarations in start tags, in either quote', () => {
		expect(normalizeStrictMarkup(`<a xmlns="${STRICT}"><b:c xmlns:b='${STRICT}'/></a>`)).toBe(
			`<a xmlns="${TRANSITIONAL}"><b:c xmlns:b='${TRANSITIONAL}'/></a>`,
		);
	});

	it('keeps comments, CDATA sections, processing instructions and text as written', () => {
		const kept = [
			`<!-- <a xmlns="${STRICT}"> -->`,
			`<![CDATA[<a xmlns="${STRICT}">]]>`,
			`<?pi <a xmlns="${STRICT}"> ?>`,
			`xmlns="${STRICT}"`,
		];
		for (const xml of kept) expect(normalizeStrictMarkup(`<r>${xml}</r>`)).toBe(`<r>${xml}</r>`);
	});

	it('reads tags inside a section that is never closed, as the markup has no section there', () => {
		for (const open of ['<!--', '<![CDATA[', '<?']) {
			expect(normalizeStrictMarkup(`${open}<a xmlns="${STRICT}">`)).toBe(
				`${open}<a xmlns="${TRANSITIONAL}">`,
			);
		}
	});

	it('keeps a quoted > inside a start tag and a value that holds the other quote', () => {
		expect(normalizeStrictMarkup(`<a title="x>y" xmlns="${STRICT}" d='"'/>`)).toBe(
			`<a title="x>y" xmlns="${TRANSITIONAL}" d='"'/>`,
		);
	});

	it('scans unclosed sections and unterminated values in linear time', () => {
		const count = 50_000;
		const start = performance.now();
		for (const open of ['<!--', '<![CDATA[', '<?']) {
			const xml = `${open.repeat(count)}/ooxml/`;
			expect(normalizeStrictMarkup(xml)).toBe(xml);
		}
		const tag = `<a${' \t!="a'.repeat(count)}>/ooxml/`;
		expect(normalizeStrictMarkup(tag)).toBe(tag);
		expect(performance.now() - start).toBeLessThan(2_000);
	});
});
