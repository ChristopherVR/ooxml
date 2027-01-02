import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { NS, parseXml } from '../../../xml/index';
import { hasStructure } from './layout-structure';

const CORPUS = path.resolve(__dirname, '../../__tests__/fixtures/corpus');
const ROOTS = {
	slideLayout: 'p:sldLayout',
	slideMaster: 'p:sldMaster',
	theme: 'theme',
} as const;

const shape = (inside = '', id = '2'): string =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${inside}</p:spPr></p:sp>`;
const choice = (newer: string, older: string): string =>
	`<mc:AlternateContent><mc:Choice Requires="p14">${newer}</mc:Choice><mc:Fallback>${older}</mc:Fallback></mc:AlternateContent>`;
const isSound = (shapes: string, root = '', after = ''): boolean =>
	hasStructure(
		parseXml(
			`<p:sldLayout xmlns:p="${NS.p}" xmlns:a="${NS.a}" xmlns:mc="${NS.mc}" xmlns:p14="urn:newer"${root}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>${after}</p:sldLayout>`,
		),
		'p:sldLayout',
	);

describe('the structure of a layout', () => {
	it('is there in every layout, master and theme of the test decks', async () => {
		const wrong: string[] = [];
		let count = 0;
		for (const deck of readdirSync(CORPUS).filter((name) => name.endsWith('.pptx'))) {
			const zip = await JSZip.loadAsync(readFileSync(path.join(CORPUS, deck)));
			for (const name of Object.keys(zip.files)) {
				const kind = /^ppt\/\w+\/(slideLayout|slideMaster|theme)\d+\.xml$/u.exec(name)?.[1];
				if (!kind) continue;
				count += 1;
				const document = parseXml(await zip.file(name)!.async('string'));
				if (!hasStructure(document, ROOTS[kind as keyof typeof ROOTS]))
					wrong.push(`${deck} ${name}`);
			}
		}
		expect(count).toBeGreaterThan(100);
		expect(wrong).toStrictEqual([]);
	}, 60_000);

	it.each([
		['a shape', shape()],
		['a shape with all kinds of things in order', shape('<a:prstGeom prst="rect"/><a:noFill/>')],
		['a length with a unit', shape('<a:ln w="1.5pt"/>')],
		['a choice for newer readers', choice('<p14:new/>', shape())],
		['a choice in a choice', choice(choice('<p14:new/>', shape()), '')],
	])('is there with %s', (_name, shapes) => {
		expect(isSound(shapes)).toBe(true);
	});

	it.each([
		['an element nobody knows', '<p:bogus/>'],
		['one of a newer version', '<p14:new/>'],
		['one nobody knows for older readers', choice('', '<p:bogus/>')],
		['one of a newer version for older readers', choice('', '<p14:new/>')],
		['an id that is no number', shape('', 'x')],
		['a negative id', shape('', '-1')],
		['a shape without its name', '<p:sp><p:spPr/></p:sp>'],
		['things out of order', shape('<a:noFill/><a:prstGeom prst="rect"/>')],
		['two of what there is one of', shape('<a:noFill/><a:noFill/>')],
		['a value of the wrong kind', shape('<a:ln w="wide"/>')],
		['an attribute nobody knows', shape('<a:ln wide="1"/>')],
		['text between elements', `text${shape()}`],
	])('is not there with %s', (_name, shapes) => {
		expect(isSound(shapes)).toBe(false);
	});

	it('may have what the file says can be left out', () => {
		expect(isSound('<p14:new/>', ' mc:Ignorable="p14"')).toBe(true);
		expect(isSound(shape(), ' mc:Ignorable="p15"')).toBe(false);
	});

	it('is looked at once however choices are nested', () => {
		let shapes = '';
		for (let depth = 0; depth < 40; depth += 1)
			shapes = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${choice('', '')}${choice(shapes, '')}</p:grpSp>`;
		expect(isSound(shapes)).toBe(true);
		expect(isSound(shapes, '', '<p:bogus/>')).toBe(false);
	});
});
