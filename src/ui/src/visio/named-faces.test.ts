import { afterEach, describe, expect, it, vi } from 'vitest';
import { drawingFontFamily, primaryFontFamily, visioFontStack } from './font-stack';
import { namedFace, namedFaceRules, standInFaces, useNamedFace } from './named-faces';

afterEach(() => vi.unstubAllGlobals());

describe('fonts named after one of their styles', () => {
	it('asks for the installed face by its full name', () => {
		expect(namedFace('Gill Sans Ultra Bold')).toEqual({
			family: 'Gill Sans Ultra Bold (face)',
			source: 'local("Gill Sans Ultra Bold")',
			descriptors: {},
		});
		for (const name of [
			'Bodoni MT Poster Compressed',
			'Eras Light ITC',
			'Franklin Gothic Demi Cond',
		])
			expect(namedFace(name)?.source).toBe(`local("${name}")`);
	});
	it('takes the part of the variable font Bahnschrift', () => {
		expect(namedFace('Bahnschrift Light Condensed')).toMatchObject({
			source: 'local("Bahnschrift")',
			descriptors: { weight: '300', stretch: '75%' },
		});
		// Windows cuts long names.
		expect(namedFace('Bahnschrift SemiBold SemiConden')?.descriptors).toEqual({
			weight: '600',
			stretch: '87.5%',
		});
		expect(namedFace('Bahnschrift Condensed')?.descriptors).toEqual({
			weight: '400',
			stretch: '75%',
		});
	});
	it('leaves other names alone, and names that could leave the style sheet', () => {
		for (const name of [
			'Arial',
			'Bahnschrift',
			'Bold',
			'Boldface Two',
			'X Bold");}*{x:y',
			'X\\ Bold',
		])
			expect(namedFace(name), name).toBeUndefined();
	});
	it('stands behind the family of the drawing, which still names the font', () => {
		const stack = visioFontStack('Gill Sans Ultra Bold');
		expect(stack).toMatch(/^"Gill Sans Ultra Bold", "Gill Sans Ultra Bold \(face\)", /);
		expect(primaryFontFamily(stack)).toBe('Gill Sans Ultra Bold');
		// The browser finds this name, but draws it too wide.
		const narrow = visioFontStack('Bahnschrift Condensed');
		expect(narrow).toMatch(/^"Bahnschrift Condensed \(face\)", "Bahnschrift Condensed", /);
		expect(primaryFontFamily(narrow)).toBe('Bahnschrift Condensed');
		expect(drawingFontFamily(narrow)).toBe('Bahnschrift Condensed');
	});
	it('adds a face to the page once', () => {
		const add = vi.fn();
		vi.stubGlobal(
			'FontFace',
			class {
				constructor(
					readonly family: string,
					readonly source: string,
				) {}
			},
		);
		vi.stubGlobal('document', { fonts: { add } });
		useNamedFace('Rockwell Extra Bold');
		useNamedFace('Rockwell Extra Bold');
		expect(add).toHaveBeenCalledTimes(1);
		expect(add.mock.calls[0]![0]).toMatchObject({
			family: 'Rockwell Extra Bold (face)',
			source: 'local("Rockwell Extra Bold")',
		});
	});
	it('writes the rules for a picture that stands on its own', () => {
		const lists = ['Rockwell Nova Cond', 'Bahnschrift Light Condensed', 'Arial'].map((family) =>
			visioFontStack(family),
		);
		const rules = namedFaceRules([...lists, lists[0]!])
			.split('@font-face')
			.slice(1);
		expect(rules.map((rule) => /"([^"]+)"/u.exec(rule)![1])).toEqual([
			'Rockwell Nova Cond (face)',
			'Calibri (like)',
			'Calibri (like)',
			'Bahnschrift Light Condensed (face)',
		]);
		expect(rules[0]).toBe(
			'{font-family:"Rockwell Nova Cond (face)";src:local("Rockwell Nova Cond")}',
		);
		expect(rules[2]).toMatch(
			/src:local\("Arial Bold"\), .+;font-weight:bold;size-adjust:87%;unicode-range:U.+\}$/,
		);
		expect(rules[3]).toMatch(/;src:local\("Bahnschrift"\);font-weight:300;font-stretch:75%\}$/);
		expect(namedFaceRules([lists[2]!])).toBe('');
	});
});

describe('fonts that the reader does not have', () => {
	it('takes a common font in the width of the missing one', () => {
		const [regular, bold] = standInFaces('Calibri');
		expect(regular!.source).toMatch(/^local\("Arial"\), local\("Arimo"\)/);
		const unicodeRange = expect.stringMatching(/^U\+0-17F,U\+370-491,/);
		expect(regular!.descriptors).toEqual({ weight: 'normal', sizeAdjust: '90%', unicodeRange });
		// WebKit finds no face by the name of its bold, only the family.
		expect(bold!.source).toMatch(/^local\("Arial Bold"\), .+, local\("Arial"\), /);
		expect(bold!.descriptors).toEqual({ weight: 'bold', sizeAdjust: '87%', unicodeRange });
		expect(standInFaces('ARIAL NARROW')[0]!.descriptors.sizeAdjust).toBe('82%');
		expect(standInFaces('Cambria')[0]!.source).toMatch(/^local\("Times New Roman"\)/);
		expect(standInFaces('Consolas')[0]!.source).toMatch(/^local\("Courier New"\)/);
	});
	it('leaves letters that the font does not have to Calibri, as Visio does', () => {
		// Calisto MT has no Cyrillic: they came from the stand-in even where the font is installed.
		for (const name of ['Calisto MT', 'Gill Sans MT', 'Rockwell'])
			for (const face of standInFaces(name))
				expect(face.descriptors.unicodeRange).toMatch(/^U\+0-AE,U\+B0-B6,U\+B8-FF,U\+2013-/);
	});
	it('stands behind the font and its free copy', () => {
		expect(visioFontStack('Calibri')).toMatch(/^"Calibri", "Carlito", "Calibri \(like\)", /);
		expect(visioFontStack('Verdana')).toMatch(/^"Verdana", "Verdana \(like\)", /);
		expect(visioFontStack('Copperplate Gothic Bold')).toMatch(
			/^"Copperplate Gothic Bold", "Copperplate Gothic Bold \(face\)", "Copperplate Gothic Bold \(like\)", /,
		);
		expect(drawingFontFamily(visioFontStack('Verdana'))).toBe('Verdana');
	});
	it('stands behind the free copies of Arial Narrow and Segoe UI too', () => {
		expect(visioFontStack('Arial Narrow')).toMatch(
			/^"Arial Narrow", "Arial Narrow \(face\)", "Liberation Sans Narrow", "Arial Narrow \(like\)", /,
		);
		expect(visioFontStack('Segoe UI')).toMatch(/^"Segoe UI", "Selawik", "Segoe UI \(like\)", /);
		for (const weight of ['Light', 'Semibold']) {
			const stack = visioFontStack(`Segoe UI ${weight}`);
			expect(stack.split(', ').slice(0, 5)).toEqual([
				`"Segoe UI ${weight}"`,
				`"Segoe UI ${weight} (face)"`,
				'"Segoe UI"',
				`"Selawik ${weight}"`,
				`"Segoe UI ${weight} (like)"`,
			]);
			expect(drawingFontFamily(stack)).toBe(`Segoe UI ${weight}`);
		}
		// Selawik has no copy of the black one, which is wider.
		expect(visioFontStack('Segoe UI Black')).toMatch(/ \(face\)", "Segoe UI Black \(like\)", /);
	});
	it('draws a font that Windows does not bring as Visio does, in Calibri', () => {
		expect(standInFaces('Some Font')).toEqual([]);
		expect(visioFontStack('Some Font')).toMatch(/"Calibri", "Carlito", "Calibri \(like\)"/);
		expect(visioFontStack('Helvetica')).toMatch(
			/^"Calibri", "Carlito", "Calibri \(like\)", "Helvetica"/,
		);
		expect(drawingFontFamily(visioFontStack('Helvetica'))).toBe('Helvetica');
	});
	it('leaves the common fonts alone', () => {
		for (const name of ['Arial', 'Times New Roman', 'Courier New'])
			expect(visioFontStack(name)).not.toContain('(like)');
	});
});
