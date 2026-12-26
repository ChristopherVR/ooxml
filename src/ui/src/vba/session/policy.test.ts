import type { VbaRunnableModule } from 'ooxml-core/vba';
import { expect, it } from 'vitest';
import { documentClassOf } from './policy';

const module = (base: string, name = 'Sheet1'): VbaRunnableModule => ({
	name,
	kind: 'document',
	source: `Attribute VB_Name = "${name}"\r\nAttribute VB_Base = "${base}"\r\n`,
});

it('reads the class of a document module from the bases it knows only', () => {
	expect(documentClassOf('excel', module('0{00020819-0000-0000-C000-000000000046}'))).toBe(
		'Workbook',
	);
	for (const base of ['constructor', '__proto__', 'toString', 'nothing'])
		expect(documentClassOf('excel', module(base))).toBe('Worksheet');
});
