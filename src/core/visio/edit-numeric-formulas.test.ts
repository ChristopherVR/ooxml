import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { fixture, cell, shape, section, row, rectangle } from './test-fixtures';

const dimensions =
	cell('PinX', 2) +
	cell('PinY', 3) +
	cell('Width', 3) +
	cell('Height', 4) +
	cell('LocPinX', 1.5, 'Width*0.5') +
	cell('LocPinY', 2, 'Height*0.5');
const user = (name: string, value: number, formula = '') =>
	`<Row N="${name}">${cell('Value', value, formula)}</Row>`;
const geometry = section(
	'Geometry',
	row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
		row(
			2,
			'LineTo',
			cell('X', 1.5, 'IF(BITAND(User.Mask,1),Width*0,Width*0.5)') +
				cell('Y', 4, 'IF(AND(User.Enabled,NOT(User.Disabled)),Height,0)'),
		) +
		row(3, 'LineTo', cell('X', 5, 'SQRT(Width^2+Height^2)') + cell('Y', 0)),
);
const users = section(
	'User',
	user('Mask', 0, 'IF(Width/Height>1,1,0)') +
		user('Enabled', 1, 'OR(Width>0,Height>0)') +
		user('Disabled', 0) +
		user('Remainder', 0, 'MODULUS(Width/Height,1)'),
);
const source = (extra = '', extraUser = '') =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', dimensions + users.replace('</Section>', extraUser + '</Section>') + geometry + extra)}${shape('10', dimensions + rectangle + section('User', user('Follow', 1, 'BITXOR(Sheet.1!User.Mask,1)')))}</Shapes>`,
			},
			{
				id: '1',
				contents: `<Shapes>${shape('2', dimensions + rectangle + section('User', user('Independent', 9, 'ROUND(8.9,0)')))}</Shapes>`,
			},
		],
		edit: (zip) => {
			zip.file('custom/unknown.bin', new Uint8Array([17, 33, 0, 255]));
		},
	});
const resize = { type: 'resize-shape' as const, pageId: '0', shapeId: '1', width: 6, height: 2 };
async function caches(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const doc = parseXml(await zip.file('visio/pages/page1.xml')!.async('string'));
	const formulas = new Map<string, string>();
	for (const node of Array.from(doc.documentElement.getElementsByTagName('*')))
		if (node.hasAttribute('F')) formulas.set(node.getAttribute('F')!, node.getAttribute('V')!);
	return { zip, formulas };
}
describe('numeric formula cache transactions', () => {
	it('retains LANGUAGE formulas and refreshes their cached results on resize and reopen', async () => {
		const formula = 'IF(Width>Height,LANGUAGE("es-es"),LANGUAGE("en-us"))';
		const original = await source('', user('Locale', 1033, formula.replaceAll('"', '&quot;')));
		const result = await editVsdx(original, [resize]);
		expect(result.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect((await caches(result.bytes)).formulas.get(formula)).toBe('3082');
		const reverted = await editVsdx(result.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(reverted.bytes)).formulas.get(formula)).toBe('1033');
	});

	it('refreshes guarded references to unchanged saved cell errors without rewriting them', async () => {
		const errors =
			'<Row N="Unavailable"><Cell N="Value" V="12" F="NA()" E="#N/A"/></Row>' +
			'<Row N="Division"><Cell N="Value" V="13" F="1/0" E="#DIV/0!"/></Row>';
		const formulas = [
			['IF(ISERRNA(User.Unavailable),Height/1in,99)', 4, 2],
			['IF(ISERR(User.Division),Width/1in,99)', 3, 6],
			['IF(ISERR(User.Unavailable),99,Width/1in)', 3, 6],
			['IF(ISERROR(User.Unavailable),Width/1in,99)', 3, 6],
			['IF(ISERRNA(User.Division),99,Width/1in)', 3, 6],
			['IFERROR(User.Unavailable,Height/1in)', 4, 2],
		] as const;
		const original = await source(
			'',
			errors + formulas.map(([formula, before], i) => user('Guard' + i, before, formula)).join(''),
		);
		const result = await editVsdx(original, [resize]);
		expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(result.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const saved = await caches(result.bytes);
		for (const [formula, , after] of formulas)
			expect(saved.formulas.get(formula)).toBe(String(after));
		const page = await saved.zip.file('visio/pages/page1.xml')!.async('string');
		expect(page).toContain('V="12" F="NA()" E="#N/A"');
		expect(page).toContain('V="13" F="1/0" E="#DIV/0!"');
		const reopenedDrawing = await parseVsdx(result.bytes);
		const edited = reopenedDrawing.pages[0]!.shapes[0]!;
		expect(edited.width).toBe(6);
		expect(edited.height).toBe(2);
		const reverted = await caches(
			(await editVsdx(result.bytes, [{ ...resize, width: 3, height: 4 }])).bytes,
		);
		for (const [formula, before] of formulas)
			expect(reverted.formulas.get(formula)).toBe(String(before));
		expect(await saved.zip.file('custom/unknown.bin')!.async('uint8array')).toEqual(
			await (await caches(original)).zip.file('custom/unknown.bin')!.async('uint8array'),
		);
	});

	it('refreshes caches guarded by a saved value error while rejecting other error kinds', async () => {
		// Microsoft documents 5 + "House" as a value error, not a division or unavailable error.
		const errors = [
			'<Row N="WrongType"><Cell N="Value" V="12" F="5+&quot;House&quot;" E="#VALUE!"/></Row>',
			'<Row N="Division"><Cell N="Value" V="13" F="1/0" E="#DIV/0!"/></Row>',
			'<Row N="Unavailable"><Cell N="Value" V="14" F="NA()" E="#N/A"/></Row>',
		];
		const formulas = [
			['IF(ISERRVALUE(User.WrongType),Width/1in,99)', 3, 6],
			['IF(ISERRVALUE(User.Division),99,Height/1in)', 4, 2],
			['IF(ISERRVALUE(User.Unavailable),99,Width/1in)', 3, 6],
		] as const;
		const original = await source(
			'',
			errors.join('') +
				formulas.map(([formula, before], i) => user('ValueGuard' + i, before, formula)).join(''),
		);
		const result = await editVsdx(original, [resize]);
		expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(result.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const saved = await caches(result.bytes);
		const page = await saved.zip.file('visio/pages/page1.xml')!.async('string');
		for (const error of errors) expect(page).toContain(error);
		for (const [formula, , after] of formulas)
			expect(saved.formulas.get(formula)).toBe(String(after));
		const reopenedDrawing = await parseVsdx(result.bytes);
		const edited = reopenedDrawing.pages[0]!.shapes[0]!;
		expect([edited.width, edited.height]).toEqual([6, 2]);
		const restored = await caches(
			(await editVsdx(result.bytes, [{ ...resize, width: 3, height: 4 }])).bytes,
		);
		for (const [formula, before] of formulas)
			expect(restored.formulas.get(formula)).toBe(String(before));
	});

	it('still refuses unguarded, unrecognized or affected saved cell errors', async () => {
		const invalid = [
			'<Row N="Bad"><Cell N="Value" V="12" F="NA()" E="#N/A"/></Row>' +
				user('Use', 3, 'Width/1in+User.Bad'),
			'<Row N="Bad"><Cell N="Value" V="12" F="NA()" E="#OTHER!"/></Row>' +
				user('Use', 3, 'IFERROR(User.Bad,Width/1in)'),
			'<Row N="Bad"><Cell N="Value" V="12" F="IF(Width/1in>0,NA(),1)" E="#N/A"/></Row>' +
				user('Use', 3, 'IFERROR(User.Bad,Width/1in)'),
		];
		for (const formulas of invalid) {
			const original = await source('', formulas);
			const input = original.slice();
			await expect(editVsdx(original, [resize])).rejects.toMatchObject({
				code: 'EDIT_FORMULA_ERROR',
			});
			expect(original).toEqual(input);
		}
	});

	it('recalculates transitive bit/logical geometry and squared-distance caches atomically', async () => {
		const original = await source(),
			snapshot = original.slice();
		const result = await editVsdx(original, [resize]);
		const before = await caches(original),
			after = await caches(result.bytes);
		expect(after.formulas.get('IF(Width/Height>1,1,0)')).toBe('1');
		expect(after.formulas.get('IF(BITAND(User.Mask,1),Width*0,Width*0.5)')).toBe('0');
		expect(after.formulas.get('IF(AND(User.Enabled,NOT(User.Disabled)),Height,0)')).toBe('2');
		expect(Number(after.formulas.get('SQRT(Width^2+Height^2)'))).toBeCloseTo(Math.sqrt(40), 12);
		expect(after.formulas.get('MODULUS(Width/Height,1)')).toBe('0');
		expect(after.formulas.get('BITXOR(Sheet.1!User.Mask,1)')).toBe('0');
		expect([...after.formulas.keys()].sort()).toEqual([...before.formulas.keys()].sort());
		for (const [name, entry] of Object.entries(before.zip.files))
			if (!entry.dir && !result.changedParts.includes(name))
				expect(await after.zip.file(name)!.async('uint8array'), name).toEqual(
					await entry.async('uint8array'),
				);
		expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(original).toEqual(snapshot);
		const parsed = await parseVsdx(result.bytes);
		expect([parsed.pages[0]!.shapes[0]!.width, parsed.pages[0]!.shapes[0]!.height]).toEqual([6, 2]);
		const roundtrip = await editVsdx(result.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect(
			(await caches(roundtrip.bytes)).formulas.get('IF(BITAND(User.Mask,1),Width*0,Width*0.5)'),
		).toBe('1.5');
		expect((await caches(roundtrip.bytes)).formulas.get('BITXOR(Sheet.1!User.Mask,1)')).toBe('1');
	});
	it('updates native MOD and MODULUS caches independently after a resize', async () => {
		const mod = '_MOD(-Width,2IN)';
		const modulus = 'MODULUS(-Width,2IN)';
		const typed = (name: string, formula: string) =>
			`<Row N="${name}"><Cell N="Value" V="1" U="DL" F="${formula}"/></Row>`;
		const original = await source('', typed('Legacy', mod) + typed('Modern', modulus));
		const result = await editVsdx(original, [{ ...resize, width: 4.5 }]);
		expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
		const { formulas } = await caches(result.bytes);
		expect(formulas.get(mod)).toBe('0.5');
		expect(formulas.get(modulus)).toBe('1.5');
	});
	it('refreshes Gregorian date fields when a resize changes a numeric serial', async () => {
		const formula = 'DAYOFYEAR(Width/1 in+36582)';
		const original = await source('', user('Day', 60, formula));
		const resized = await editVsdx(original, [resize]);
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('63');
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('60');
	});

	it('resaves the Gregorian day-of-year cache for dimension-derived date text', async () => {
		const formula = 'DAYOFYEAR("2024-02-"&INT(Width/1 in))';
		const original = await source(
			'',
			user('Ordinal', 34, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')),
		);
		const resized = await editVsdx(original, [resize]);
		const saved = await caches(resized.bytes);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect(saved.formulas.get(formula)).toBe('37');
		expect((await parseVsdx(resized.bytes)).pages[0]!.shapes[0]!.width).toBe(6);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('34');
	});

	it('refreshes native calendar fields for dimension-derived date text after a resize', async () => {
		const cases = [
			['CalYear', 'YEAR("202"&INT(Width/1 in)&"-02-09")', 2023, 2026],
			['CalMonth', 'MONTH("2024-"&INT(Width/1 in)&"-09")', 3, 6],
			['CalDay', 'DAY("2024-02-"&INT(Width/1 in)&" 23:59:59")', 3, 6],
			['Invalid', 'IFERROR(DAY("2024-02-"&(26+INT(Width/1 in))),-1)', 29, -1],
		] as const;
		const original = await source(
			'',
			cases
				.map(([name, formula, before]) =>
					user(name, before, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')),
				)
				.join(''),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const saved = await caches(resized.bytes);
		for (const [, formula, , after] of cases) {
			expect(saved.formulas.get(formula)).toBe(String(after));
		}
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const reopened = await caches(restored.bytes);
		for (const [, formula, before] of cases) {
			expect(reopened.formulas.get(formula)).toBe(String(before));
		}
	});

	it('updates and preserves a date field with an omitted locale after save and reopen', async () => {
		const formula = 'DAYOFYEAR("2024-02-"&INT(Width/1 in),)';
		const original = await source(
			'',
			user('Ordinal', 34, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('37');
		const reopened = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(reopened.bytes)).formulas.get(formula)).toBe('34');
	});

	it('updates 24-hour text clock caches when a resize changes the clock', async () => {
		const formulas = ['HOUR', 'MINUTE', 'SECOND'].map(
			(name) => name + '("1"&INT(Width/1 in)&":4"&INT(Width/1 in)&":2"&INT(Width/1 in))',
		);
		const original = await source(
			'',
			formulas
				.map((formula, i) =>
					user(
						'Clock' + i,
						[13, 43, 23][i]!,
						formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;'),
					),
				)
				.join(''),
		);
		const resized = await editVsdx(original, [resize]);
		const saved = await caches(resized.bytes);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect(formulas.map((formula) => saved.formulas.get(formula))).toEqual(['16', '46', '26']);
		expect((await parseVsdx(resized.bytes)).pages[0]!.shapes[0]!.width).toBe(6);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const reopened = await caches(restored.bytes);
		expect(formulas.map((formula) => reopened.formulas.get(formula))).toEqual(['13', '43', '23']);
	});

	it('refreshes year-first date and time caches with a verified locale after reopening', async () => {
		const day = 'DAY("2024-02-2"&INT(Width/1 in),1031)';
		const hour = 'HOUR("2024-02-29 1"&INT(Width/1 in)&":30:15",1041)';
		const escaped = (formula: string) => formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;');
		const original = await source(
			'',
			user('Day', 23, escaped(day)) + user('Hour', 13, escaped(hour)),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const saved = (await caches(resized.bytes)).formulas;
		expect([saved.get(day), saved.get(hour)]).toEqual(['26', '16']);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const reopened = (await caches(restored.bytes)).formulas;
		expect([reopened.get(day), reopened.get(hour)]).toEqual(['23', '13']);
	});

	it('updates an ISO fractional-second formula without rounding up after reopening', async () => {
		const formula = 'SECOND("2024-02-29T23:59:5"&INT(Width/1 in)&".999",1031)';
		const escaped = formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;');
		const original = await source('', user('Seconds', 53, escaped));
		const resized = await editVsdx(original, [resize]);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('56');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('53');
	});

	it('resaves a localized day-of-year cache through resize and reopen', async () => {
		const formula = 'DAYOFYEAR(INT(Width/1 in)&".02.2024",1031)';
		const original = await source(
			'',
			user('Ordinal', 34, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')),
		);
		const wide = await editVsdx(original, [resize]);
		expect(wide.changedParts).toEqual(['visio/pages/page1.xml']);
		expect((await caches(wide.bytes)).formulas.get(formula)).toBe('37');
		const restored = await editVsdx(wide.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('34');
	});

	it('retains the cache and marks locale-specific day-of-year text stale', async () => {
		const formula = 'DAYOFYEAR("02/"&INT(Width/1 in)&"/2024")';
		const original = await source(
			'',
			user('Ordinal', 34, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')),
		);
		const result = await editVsdx(original, [resize]);
		expect(result.diagnostics).toContainEqual(
			expect.objectContaining({
				code: 'FORMULA_STALE',
				message: expect.stringContaining('Ordinal'),
			}),
		);
		expect((await caches(result.bytes)).formulas.get(formula)).toBe('34');
	});

	it('updates MAGNITUDE and dependent scalar caches when a VSDX shape is resized', async () => {
		const distance = 'MAGNITUDE(1,Width/(1 in),2,Height/(2 in))';
		const category = 'IF(User.Distance>10,2,1)';
		const original = await source(
			'',
			user('Distance', 5, distance) + user('Category', 1, category),
		);
		const snapshot = original.slice();
		const resized = await editVsdx(original, [{ ...resize, width: 5, height: 12 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const before = await caches(original),
			after = await caches(resized.bytes);
		expect(after.formulas.get(distance)).toBe('13');
		expect(after.formulas.get(category)).toBe('2');
		expect([...after.formulas.keys()].sort()).toEqual([...before.formulas.keys()].sort());
		expect(await after.zip.file('custom/unknown.bin')!.async('uint8array')).toEqual(
			await before.zip.file('custom/unknown.bin')!.async('uint8array'),
		);
		expect(original).toEqual(snapshot);
		const parsed = await parseVsdx(resized.bytes);
		expect([parsed.pages[0]!.shapes[0]!.width, parsed.pages[0]!.shapes[0]!.height]).toEqual([
			5, 12,
		]);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredCaches = (await caches(restored.bytes)).formulas;
		expect(restoredCaches.get(distance)).toBe('5');
		expect(restoredCaches.get(category)).toBe('1');
	});

	it('preserves a cached MAGNITUDE with an unsupported unit-bearing weight', async () => {
		const formula = 'MAGNITUDE(1IN,Width,1,Height)';
		const original = await source('', user('Distance', 5, formula));
		const resized = await editVsdx(original, [resize]);
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('5');
		expect(resized.diagnostics.map((notice) => notice.code)).toContain('FORMULA_STALE');
	});

	it('updates SIGN with negative scalar fuzz on resize and restore', async () => {
		const cases = [
			['SIGN(Width/(1IN),-4)', 1],
			['SIGN(-Width/(1IN),-4)', -1],
			['SIGN(Width/(1IN),-6)', 0],
		] as const;
		const original = await source(
			'',
			cases.map(([formula], i) => user('SignedFuzz' + i, 0, formula)).join(''),
		);
		const resized = await editVsdx(original, [{ ...resize, width: 6, height: 4 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const resizedCaches = (await caches(resized.bytes)).formulas;
		for (const [formula, expected] of cases)
			expect(resizedCaches.get(formula)).toBe(String(expected));
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredCaches = (await caches(restored.bytes)).formulas;
		for (const [formula] of cases) expect(restoredCaches.get(formula)).toBe('0');
	});

	it('refreshes invariant string comparison caches on resize without rewriting formulas', async () => {
		const widthFormula = 'STRSAMEEX(UNICHAR(65310+Width/(1IN)),"A",0,131072)';
		const flagsFormula = 'STRSAMEEX(UNICHAR(65313),"a",0,131072+(Width/(1IN)>4))';
		const escape = (formula: string) => formula.replaceAll('"', '&quot;').replaceAll('>', '&gt;');
		const original = await source(
			'',
			user('WidthComparison', 1, escape(widthFormula)) +
				user('FlagsComparison', 0, escape(flagsFormula)),
		);
		const resized = await editVsdx(original, [{ ...resize, width: 6, height: 4 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const edited = (await caches(resized.bytes)).formulas;
		expect(edited.get(widthFormula)).toBe('0');
		expect(edited.get(flagsFormula)).toBe('1');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const reverted = (await caches(restored.bytes)).formulas;
		expect(reverted.get(widthFormula)).toBe('1');
		expect(reverted.get(flagsFormula)).toBe('0');
	});

	it('follows HASCATEGORY only with a verified literal category list on its own shape', async () => {
		const formula = 'HASCATEGORY("Zone"&INT(Width/(1IN)))';
		const escaped = formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;');
		const list =
			'<Row N="msvShapeCategories"><Cell N="Value" U="STR" V="Zone3;Valve ; Pump"/></Row>';
		const original = await source('', list + user('Category', 1, escaped));
		const resized = await editVsdx(original, [{ ...resize, width: 6, height: 4 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('0');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('1');
	});

	it('does not guess a category list from a formula cache', async () => {
		const formula = 'HASCATEGORY("Zone"&INT(Width/(1IN)))';
		const escaped = formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;');
		const list =
			'<Row N="msvShapeCategories"><Cell N="Value" U="STR" V="Zone3" F="LEFT(&quot;Zone3!&quot;,5)"/></Row>';
		const original = await source('', list + user('Category', 1, escaped));
		const resized = await editVsdx(original, [resize]);
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('1');
		expect(resized.diagnostics.map(({ code }) => code)).toContain('FORMULA_STALE');
	});

	it('refreshes custom-delimiter INDEX caches on resize without changing the formulas', async () => {
		const text = 'LEN(INDEX(INT(Width/(3IN))-1,"red|blues","|"))';
		const numeric = 'INT(INDEX(INT(Width/(3IN))-1,"12::345","::"))';
		const escape = (formula: string) => formula.replaceAll('"', '&quot;');
		const original = await source(
			'',
			user('Selected', 3, escape(text)) + user('Code', 12, escape(numeric)),
		);
		const resized = await editVsdx(original, [{ ...resize, width: 6, height: 4 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const updated = (await caches(resized.bytes)).formulas;
		expect(updated.get(text)).toBe('5');
		expect(updated.get(numeric)).toBe('345');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const reverted = (await caches(restored.bytes)).formulas;
		expect(reverted.get(text)).toBe('3');
		expect(reverted.get(numeric)).toBe('12');
	});

	it('refreshes INDEX fallback caches on resize without replacing the ShapeSheet formula', async () => {
		const formula = 'INT(INDEX(INT(Width/(3IN))-1,"12;34",,77))';
		const original = await source('', user('Code', 12, formula.replaceAll('"', '&quot;')));
		const resized = await editVsdx(original, [{ ...resize, width: 9, height: 4 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('77');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('12');
	});

	it('rounds a width-derived scalar up without replacing the ShapeSheet formula', async () => {
		const formula = 'INTUP(Width/7IN)';
		const original = await source('', user('Whole', 1, formula));
		const resized = await editVsdx(original, [{ ...resize, width: 8 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('2');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('1');
	});

	it('updates scalar CEILING and FLOOR caches while keeping their formulas', async () => {
		const up = 'CEILING(Width/7IN,0.25)';
		const down = 'FLOOR(-Width/7IN,-0.25)';
		const negative = 'CEILING(-Width/7IN)';
		const original = await source(
			'',
			user('Up', 0.5, up) + user('Down', -0.25, down) + user('Negative', -1, negative),
		);
		const resized = await editVsdx(original, [{ ...resize, width: 8 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const resizedCaches = (await caches(resized.bytes)).formulas;
		expect(resizedCaches.get(up)).toBe('1.25');
		expect(resizedCaches.get(down)).toBe('-1');
		expect(resizedCaches.get(negative)).toBe('-2');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredCaches = (await caches(restored.bytes)).formulas;
		expect(restoredCaches.get(up)).toBe('0.5');
		expect(restoredCaches.get(down)).toBe('-0.25');
		expect(restoredCaches.get(negative)).toBe('-1');
	});

	it('recalculates a 16-bit ShapeSheet complement when its inputs resize', async () => {
		const complement = 'BITNOT(Width/1IN)';
		const mask = 'BITAND(User.Complement,15)';
		const original = await source(
			'',
			user('Complement', 65532, complement) + user('MaskAfterComplement', 12, mask),
		);
		const resized = await editVsdx(original, [{ ...resize, width: 8 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const values = (await caches(resized.bytes)).formulas;
		expect(values.get(complement)).toBe('65527');
		expect(values.get(mask)).toBe('7');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredValues = (await caches(restored.bytes)).formulas;
		expect(restoredValues.get(complement)).toBe('65532');
		expect(restoredValues.get(mask)).toBe('12');
	});

	it('refreshes native binary masks with fractional and wrapped operands after resizing', async () => {
		const fields = [
			['And', 'BITAND(Width/1IN+0.9,15)', 3, 8],
			['Or', 'BITOR(-Width/1IN,1)', 65533, 65529],
			['Xor', 'BITXOR(65536+Width/1IN,3)', 0, 11],
		] as const;
		const original = await source(
			'',
			fields.map(([name, formula, initial]) => user(name, initial, formula)).join(''),
		);
		const resized = await editVsdx(original, [{ ...resize, width: 8 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const changed = (await caches(resized.bytes)).formulas;
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredValues = (await caches(restored.bytes)).formulas;
		for (const [, formula, initial, after] of fields) {
			expect(changed.get(formula)).toBe(String(after));
			expect(restoredValues.get(formula)).toBe(String(initial));
		}
	});

	it('recalculates a native ATAN2 angular cache on resize without replacing its formula', async () => {
		const formula = 'ATAN2(2,Width)';
		const original = await source(
			'',
			`<Row N="Heading"><Cell N="Value" V="0.588002603547568" U="DA" F="${formula}"/></Row>`,
		);
		const resized = await editVsdx(original, [{ ...resize, width: 8 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(Number((await caches(resized.bytes)).formulas.get(formula))).toBeCloseTo(
			0.244978663126864,
			14,
		);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect(Number((await caches(restored.bytes)).formulas.get(formula))).toBeCloseTo(
			0.588002603547568,
			14,
		);
	});

	it('recalculates native hyperbolic results after a resize without replacing formulas', async () => {
		const cases = [
			['Sinh', 'SINH(Width/1IN)', 10.0178749274099, 1490.47882578955],
			['Cosh', 'COSH(-Width/1IN)', 10.0676619957778, 1490.47916125218],
			['Tanh', 'TANH(Width/1IN*15DEG)', 0.655794202632673, 0.970123821165931],
		] as const;
		const original = await source(
			'',
			cases.map(([name, formula, value]) => user(name, value, formula)).join(''),
		);
		const resized = await editVsdx(original, [{ ...resize, width: 8 }]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const results = (await caches(resized.bytes)).formulas;
		for (const [, formula, , expected] of cases)
			expect(Number(results.get(formula)) / expected).toBeCloseTo(1, 14);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredResults = (await caches(restored.bytes)).formulas;
		for (const [, formula, expected] of cases)
			expect(Number(restoredResults.get(formula)) / expected).toBeCloseTo(1, 14);
	});

	it('refreshes the two-argument TRUNC cache when its scalar input changes', async () => {
		const formula = 'TRUNC(Width/7IN,2)';
		const original = await source('', user('Fraction', 0.42, formula));
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		expect((await caches(resized.bytes)).formulas.get(formula)).toBe('0.85');
		expect((await parseVsdx(resized.bytes)).pages[0]?.shapes[0]?.width).toBe(6);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		expect((await caches(restored.bytes)).formulas.get(formula)).toBe('0.42');
	});

	it('refreshes dependent TIME and SECOND caches when a shape is resized', async () => {
		const time = 'TIME(23,59,Width*10/1 in)';
		const second = 'SECOND(User.Clock)';
		const original = await source(
			'',
			'<Row N="Clock"><Cell N="Value" V="1899-12-30T23:59:30" U="DATE" F="TIME(23,59,Width*10/1 in)"/></Row>' +
				user('Seconds', 30, second),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const resizedCaches = (await caches(resized.bytes)).formulas;
		expect(resizedCaches.get(time)).toBe('1899-12-30T00:00:00');
		expect(resizedCaches.get(second)).toBe('0');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredCaches = (await caches(restored.bytes)).formulas;
		expect(restoredCaches.get(time)).toBe('1899-12-30T23:59:30');
		expect(restoredCaches.get(second)).toBe('30');
	});
	it('rounds a TIMEVALUE DATE cache without replacing the formula or its live fraction', async () => {
		const clock = 'TIMEVALUE(Width/(10998 in))';
		const seconds = 'SECOND(User.Clock)';
		const original = await source(
			'',
			'<Row N="Clock"><Cell N="Value" V="1899-12-30T00:00:24" U="DATE" F="' +
				clock +
				'"/></Row>' +
				user('Seconds', 24, seconds),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const resizedCaches = (await caches(resized.bytes)).formulas;
		expect(resizedCaches.get(clock)).toBe('1899-12-30T00:00:47');
		expect(resizedCaches.get(seconds)).toBe('47');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restoredCaches = (await caches(restored.bytes)).formulas;
		expect(restoredCaches.get(clock)).toBe('1899-12-30T00:00:24');
		expect(restoredCaches.get(seconds)).toBe('24');
	});

	it.each([
		['2026-06-06 ', ''],
		['2026-06-06 ', ','],
		['', ',1031'],
		['', ',1041'],
	])(
		'refreshes a TIMEVALUE cache from date prefix %j and locale %j without retaining the date',
		async (date, locale) => {
			const clock = 'TIMEVALUE("' + date + '"&(Width/(1 in))&":15:30"' + locale + ')';
			const hour = 'HOUR(User.Clock)';
			const original = await source(
				'',
				'<Row N="Clock"><Cell N="Value" V="1899-12-30T03:15:30" U="DATE" F="' +
					clock.replaceAll('&', '&amp;').replaceAll('"', '&quot;') +
					'"/></Row>' +
					user('Hour', 3, hour),
			);
			const resized = await editVsdx(original, [resize]);
			expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
			const changed = (await caches(resized.bytes)).formulas;
			expect(changed.get(clock)).toBe('1899-12-30T06:15:30');
			expect(changed.get(hour)).toBe('6');
			const reopened = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
			const restored = (await caches(reopened.bytes)).formulas;
			expect(restored.get(clock)).toBe('1899-12-30T03:15:30');
			expect(restored.get(hour)).toBe('3');
		},
	);

	it.each(['', ',1033', ',2057'])(
		'refreshes DATE and clock caches from ISO text with suffix %s',
		async (locale) => {
			const instant = `DATETIME("2024-02-29T0"&(Width/(1 in))&":15:30"${locale})`;
			const dateOnly = `DATEVALUE("2024-02-0"&(Width/(1 in))&"T14:30:15"${locale})`;
			const hour = `HOUR("2024-02-29T0"&(Width/(1 in))&":15:30"${locale})`;
			const escape = (formula: string) =>
				formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;');
			const dateCell = (name: string, value: string, formula: string) =>
				'<Row N="' +
				name +
				'"><Cell N="Value" V="' +
				value +
				'" U="DATE" F="' +
				escape(formula) +
				'"/></Row>';
			const original = await source(
				'',
				dateCell('Instant', '2024-02-29T03:15:30', instant) +
					dateCell('Calendar', '2024-02-03T00:00:00', dateOnly) +
					user('Hour', 3, escape(hour)),
			);
			const resized = await editVsdx(original, [resize]);
			expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
			const changed = (await caches(resized.bytes)).formulas;
			expect(changed.get(instant)).toBe('2024-02-29T06:15:30');
			expect(changed.get(dateOnly)).toBe('2024-02-06T00:00:00');
			expect(changed.get(hour)).toBe('6');
			const reopened = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
			const restored = (await caches(reopened.bytes)).formulas;
			expect(restored.get(instant)).toBe('2024-02-29T03:15:30');
			expect(restored.get(dateOnly)).toBe('2024-02-03T00:00:00');
			expect(restored.get(hour)).toBe('3');
		},
	);

	it('refreshes clock parts from computed date text after resizing and reopening', async () => {
		const clockText = '"2026-06-06 "&(Width/(1 in))&":"&(10+Width/(1 in))&":30"';
		const formulas = [
			['Hours', `HOUR(${clockText})`, 3, 6],
			['Minutes', `MINUTE(${clockText})`, 13, 16],
			['Seconds', `SECOND(${clockText})`, 30, 30],
		] as const;
		const original = await source(
			'',
			formulas
				.map(([name, formula, value]) =>
					user(name, value, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')),
				)
				.join(''),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const changed = (await caches(resized.bytes)).formulas;
		const reopened = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restored = (await caches(reopened.bytes)).formulas;
		for (const [, formula, initial, updated] of formulas) {
			expect(changed.get(formula)).toBe(String(updated));
			expect(restored.get(formula)).toBe(String(initial));
		}
	});

	it('refreshes scalar and computed-text DATEVALUE caches after a resize', async () => {
		const fromSerial = 'DATEVALUE(36582.75+Width/(1 in))';
		const fromText = 'DATEVALUE("2000-02-"&(22+Width/(1 in)))';
		const day = 'DAY(User.FromText)';
		const original = await source(
			'',
			'<Row N="FromSerial"><Cell N="Value" V="2000-02-29T00:00:00" U="DATE" F="' +
				fromSerial +
				'"/></Row>' +
				'<Row N="FromText"><Cell N="Value" V="2000-02-25T00:00:00" U="DATE" F="DATEVALUE(&quot;2000-02-&quot;&amp;(22+Width/(1 in)))"/></Row>' +
				user('Day', 25, day),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const values = (await caches(resized.bytes)).formulas;
		expect(values.get(fromSerial)).toBe('2000-03-03T00:00:00');
		expect(values.get(fromText)).toBe('2000-02-28T00:00:00');
		expect(values.get(day)).toBe('28');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restore = (await caches(restored.bytes)).formulas;
		expect(restore.get(fromSerial)).toBe('2000-02-29T00:00:00');
		expect(restore.get(fromText)).toBe('2000-02-25T00:00:00');
		expect(restore.get(day)).toBe('25');
	});

	it('refreshes a numeric DATETIME cache and dependent hour without changing formulas', async () => {
		const dateTime = 'DATETIME(35580+Width/(12 in))';
		const hour = 'HOUR(User.Timestamp)';
		const original = await source(
			'',
			'<Row N="Timestamp"><Cell N="Value" V="1997-05-30T06:00:00" U="DATE" F="' +
				dateTime +
				'"/></Row>' +
				user('Hour', 6, hour),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const updated = (await caches(resized.bytes)).formulas;
		expect(updated.get(dateTime)).toBe('1997-05-30T12:00:00');
		expect(updated.get(hour)).toBe('12');
		const reopened = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restored = (await caches(reopened.bytes)).formulas;
		expect(restored.get(dateTime)).toBe('1997-05-30T06:00:00');
		expect(restored.get(hour)).toBe('6');
	});

	it('refreshes a computed DATETIME text cache and its dependent hour', async () => {
		const formula = 'DATETIME("2026-06-06 "&(Width/(1 in))&":15:30")';
		const hour = 'HOUR(User.Timestamp)';
		const original = await source(
			'',
			'<Row N="Timestamp"><Cell N="Value" V="2026-06-06T03:15:30" U="DATE" F="' +
				formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;') +
				'"/></Row>' +
				user('Hour', 3, hour),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const changed = (await caches(resized.bytes)).formulas;
		expect(changed.get(formula)).toBe('2026-06-06T06:15:30');
		expect(changed.get(hour)).toBe('6');
		const reopened = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const restored = (await caches(reopened.bytes)).formulas;
		expect(restored.get(formula)).toBe('2026-06-06T03:15:30');
		expect(restored.get(hour)).toBe('3');
	});

	it.each([
		['', 0, 15, 18],
		[',1031', 0, 15, 18],
		['', 10, 13, 16],
		[',1031', 10, 13, 16],
	])(
		'refreshes a year-first PM timestamp and its dependent ShapeSheet fields (locale %s, hour offset %s)',
		async (locale, offset, before, after) => {
			const timestamp = `DATETIME("2026-12-11 "&(${offset}+Width/(1 in))&":34:05 PM"${locale})`;
			const hour = 'HOUR(User.Timestamp)';
			const weekday = 'WEEKDAY(User.Timestamp)';
			const original = await source(
				'',
				`<Row N="Timestamp"><Cell N="Value" V="2026-12-11T${before}:34:05" U="DATE" F="` +
					timestamp.replaceAll('&', '&amp;').replaceAll('"', '&quot;') +
					'"/></Row>' +
					user('Hour', before, hour) +
					user('Weekday', 5, weekday),
			);
			const changed = await editVsdx(original, [resize]);
			expect(changed.changedParts).toEqual(['visio/pages/page1.xml']);
			const saved = (await caches(changed.bytes)).formulas;
			expect(saved.get(timestamp)).toBe(`2026-12-11T${after}:34:05`);
			expect(saved.get(hour)).toBe(String(after));
			expect(saved.get(weekday)).toBe('5');
			const reopened = await parseVsdx(changed.bytes);
			expect(reopened.pages[0]!.shapes[0]!.width).toBe(6);
			const restored = (
				await caches((await editVsdx(changed.bytes, [{ ...resize, width: 3, height: 4 }])).bytes)
			).formulas;
			expect(restored.get(timestamp)).toBe(`2026-12-11T${before}:34:05`);
			expect(restored.get(hour)).toBe(String(before));
		},
	);

	it.each(['', ',1031', ',1041'])(
		'refreshes a standalone DATETIME clock without changing the base date (%s)',
		async (locale) => {
			const clock = '""&(Width/(1 in))&":15:30"';
			const instant = 'DATETIME(' + clock + locale + ')';
			const weekday = 'WEEKDAY(' + clock + locale + ')';
			const hour = 'HOUR(User.Instant)';
			const xml = (formula: string) => formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;');
			const original = await source(
				'',
				'<Row N="Instant"><Cell N="Value" V="1899-12-30T03:15:30" U="DATE" F="' +
					xml(instant) +
					'"/></Row>' +
					user('Weekday', 6, xml(weekday)) +
					user('Hour', 3, hour),
			);
			const resized = await editVsdx(original, [resize]);
			expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
			expect(resized.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
			const edited = (await caches(resized.bytes)).formulas;
			expect(edited.get(instant)).toBe('1899-12-30T06:15:30');
			expect(edited.get(weekday)).toBe('6');
			expect(edited.get(hour)).toBe('6');
			const restored = (
				await caches((await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }])).bytes)
			).formulas;
			expect(restored.get(instant)).toBe('1899-12-30T03:15:30');
			expect(restored.get(hour)).toBe('3');
		},
	);

	it('refreshes a normalized DATE and its dependent ShapeSheet fields on save and reopen', async () => {
		const calendar = 'DATE(2024,12+INT(Width/(1 in)),0)';
		const year = 'YEAR(User.Calendar)';
		const month = 'MONTH(User.Calendar)';
		const day = 'DAY(User.Calendar)';
		const weekday = 'WEEKDAY(User.Calendar)';
		const original = await source(
			'',
			'<Row N="Calendar"><Cell N="Value" V="2024-12-31T00:00:00" U="DATE" F="' +
				calendar +
				'"/></Row>' +
				user('Year', 2024, year) +
				user('Month', 12, month) +
				user('Day', 31, day) +
				user('Weekday', 2, weekday),
		);
		const changed = await editVsdx(original, [resize]);
		expect(changed.changedParts).toEqual(['visio/pages/page1.xml']);
		expect(changed.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const saved = (await caches(changed.bytes)).formulas;
		expect(saved.get(calendar)).toBe('2025-05-31T00:00:00');
		expect(saved.get(year)).toBe('2025');
		expect(saved.get(month)).toBe('5');
		expect(saved.get(day)).toBe('31');
		expect(saved.get(weekday)).toBe('6');
		const reopened = await parseVsdx(changed.bytes);
		expect(reopened.pages[0]!.shapes[0]!.width).toBe(6);
	});

	it('refreshes transitive weekday and schedule values when a shape is resized', async () => {
		const weekday = 'WEEKDAY(36582.75+Width/(1 in))';
		const date = 'WEEKDAY(DATEVALUE(36582.75+Width/(1 in)))';
		const pick = 'IF(User.Day>2,25,15)';
		const original = await source(
			'',
			user('Day', 2, weekday) + user('Date', 2, date) + user('Schedule', 15, pick),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const changed = (await caches(resized.bytes)).formulas;
		expect(changed.get(weekday)).toBe('5');
		expect(changed.get(date)).toBe('5');
		expect(changed.get(pick)).toBe('25');
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const originals = (await caches(restored.bytes)).formulas;
		expect(originals.get(weekday)).toBe('2');
		expect(originals.get(date)).toBe('2');
		expect(originals.get(pick)).toBe('15');
	});

	it('refreshes ShapeSheet clock fields when the shape is resized', async () => {
		const fields = [
			['Hour', 6, 12, 'HOUR(36526+Width/12 in)'],
			['Minute', 3, 6, 'MINUTE(Width/1440 in)'],
			['Second', 3, 6, 'SECOND(Width/86400 in)'],
			['HourText', 15, 18, 'HOUR((Width/(1 in))&":30 PM")'],
			['MinuteText', 3, 6, 'MINUTE("7:"&(Width/(1 in))&" PM")'],
			['SecondText', 3, 6, 'SECOND("7:30:"&(Width/(1 in))&" PM")'],
		] as const;
		const original = await source(
			'',
			fields
				.map(([name, initial, , formula]) =>
					user(name, initial, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')),
				)
				.join(''),
		);
		const resized = await editVsdx(original, [resize]);
		expect(resized.changedParts).toEqual(['visio/pages/page1.xml']);
		const restored = await editVsdx(resized.bytes, [{ ...resize, width: 3, height: 4 }]);
		const resizedCaches = (await caches(resized.bytes)).formulas;
		const restoredCaches = (await caches(restored.bytes)).formulas;
		for (const [, initial, changed, formula] of fields) {
			expect(resizedCaches.get(formula)).toBe(String(changed));
			expect(restoredCaches.get(formula)).toBe(String(initial));
		}
	});

	it('retains protections and mutation isolation for failures after numeric closure work', async () => {
		for (const [extra, extraUser] of [
			[cell('LockWidth', 1), ''],
			['', user('Bad', 0, 'BITAND(Width/Height*2147483648,1)')],
			['', user('WrongUnit', 0, 'Width*Height')],
			['', user('CycleA', 0, 'IF(Width>0,User.CycleB,0)') + user('CycleB', 0, 'ABS(User.CycleA)')],
		]) {
			const original = await source(extra, extraUser),
				snapshot = original.slice();
			const transaction = editVsdx(original, [resize]);
			if (extraUser?.includes('N="Bad"'))
				await expect(transaction).rejects.toThrow(/signed 32-bit input/);
			else if (extraUser?.includes('N="WrongUnit"'))
				await expect(transaction).rejects.toMatchObject({ code: 'EDIT_FORMULA_UNIT' });
			else await expect(transaction).rejects.toThrow();
			expect(original).toEqual(snapshot);
		}
		const protectedSource = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', dimensions.replace(cell('Width', 3), cell('Width', 3, 'GUARD(3)')) + rectangle)}</Shapes>`,
				},
			],
		});
		await expect(editVsdx(protectedSource, [resize])).rejects.toMatchObject({
			code: 'EDIT_PROTECTED_CELL',
		});
	});
});
