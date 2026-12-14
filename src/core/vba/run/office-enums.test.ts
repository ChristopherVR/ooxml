import { describe, expect, it } from 'vitest';
import {
	VbaHostObjects,
	VbaProtocolError,
	VbaRunner,
	excelVbaHost,
	powerPointVbaHost,
	visioVbaHost,
	wordVbaHost,
} from './index';
import { channel } from './test-channel';

describe('Office enumeration members', () => {
	it.each([
		[
			excelVbaHost({
				name: () => 'Book.xlsm',
				activeSheet: () => 0,
				sheets: () => [],
				readOnly: () => true,
			}),
			'xlUp',
			-4162,
		],
		[wordVbaHost({ name: () => 'Letter.docm', text: () => '' }), 'wdCollapseStart', 1],
		[powerPointVbaHost({ name: () => 'Pitch.pptm', pages: () => [] }), 'msoTrue', -1],
		[
			visioVbaHost({ name: () => 'Map.vsdm', activePage: () => 0, pages: () => [] }),
			'visTypeShape',
			3,
		],
	] as const)(
		'resolves %s constant %s in declarations, procedures and the Immediate window',
		async (host, name, expected) => {
			const objects = new VbaHostObjects();
			const bindings = host(objects);
			const printed: string[] = [];
			const runner = new VbaRunner({
				objects,
				start: channel,
				debug: (text) => printed.push(text),
			});
			try {
				const source = [
					'Option Explicit',
					'Public Const Direction As Long = ' + name,
					'Function Probe() As Long',
					'Probe = Direction + ' + name.toUpperCase(),
					'End Function',
					'Function Shadow() As Long',
					'Dim ' + name + ' As Long',
					name + ' = 8',
					'Shadow = ' + name,
					'End Function',
				].join('\r\n');
				const result = await runner.load({
					...bindings,
					modules: [{ name: 'OoEnums1', kind: 'standard', source }],
				});
				expect(result.diagnostics).toEqual([]);
				expect(result.procedures.map((p) => p.name)).toEqual(['Probe', 'Shadow']);
				expect(await runner.run('Probe')).toMatchObject({ value: { t: 'long', v: expected * 2 } });
				expect(await runner.run('Shadow')).toMatchObject({ value: { t: 'long', v: 8 } });
				expect(await runner.immediate('?' + name)).toMatchObject({ status: 'completed' });
				expect(printed.join('').trim()).toBe(String(expected));
			} finally {
				runner.dispose();
			}
		},
	);

	it('combines document and form constants without accepting conflicts or partial writes', () => {
		const objects = new VbaHostObjects();
		objects.defineEnum({ xlUp: -4162 });
		objects.defineEnum({ vbModeless: 0 });
		objects.defineEnum({ vbModeless: 0 });
		expect(() => objects.defineEnum({ Other: 1, XLUP: 2 })).toThrow(VbaProtocolError);
		expect(objects.enumSource()).toBe(
			'Public Const xlUp As Long = -4162\r\nPublic Const vbModeless As Long = 0\r\n',
		);
	});

	it('accepts only bounded identifiers and Long values in declarations', () => {
		for (const values of [
			{ 'Bad\r\nSub M()': 1 },
			{ Invalid: 0.25 },
			{ Invalid: 2147483648 },
			Object.fromEntries(Array.from({ length: 257 }, (_, i) => ['X' + i, i])),
		])
			expect(() => new VbaHostObjects().defineEnum(values)).toThrow(VbaProtocolError);
	});
});
