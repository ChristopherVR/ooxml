import { describe, expect, it } from 'vitest';
import type { Workbook } from '../model';
import { unsupportedSourceChanges } from './merge-residual';

// The root element name of a source part is looked up among the part kinds
// the merge owns; a root called like a member of Object.prototype is an unknown part kind.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const enc = (text: string) => new TextEncoder().encode(text);

const bookWith = (root: string): Workbook =>
	({
		source: {
			parts: new Map<string, Uint8Array>([
				[
					'[Content_Types].xml',
					enc(
						'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
					),
				],
				['xl/worksheets/sheet1.xml', enc(`<${root}><child/></${root}>`)],
			]),
		},
	}) as unknown as Workbook;

describe('merge residual source part roots', () => {
	it('still checks a real worksheet part', () => {
		expect(
			unsupportedSourceChanges([
				bookWith('worksheet'),
				bookWith('worksheet'),
				bookWith('worksheet'),
			]),
		).toEqual([]);
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads a part with the root <${name}> like an unknown part`, () => {
			const books = [bookWith(name), bookWith(name), bookWith(name)];
			expect(unsupportedSourceChanges(books)).toEqual(
				unsupportedSourceChanges([
					bookWith('notARoot'),
					bookWith('notARoot'),
					bookWith('notARoot'),
				]),
			);
		});
	}
});
