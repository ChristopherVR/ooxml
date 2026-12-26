// @vitest-environment node
import { readFile } from 'node:fs/promises';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../..';
import type { PptxElement } from '../../core/types';
import { deleteSlideInk, hasDeletableInk } from './delete-ink';

const box = { x: 0, y: 0, width: 10, height: 10 };
const ink = (id: string, extra = {}) =>
	({ id, type: 'ink', ...box, inkPaths: ['M 0 0 L 5 5'], ...extra }) as PptxElement;
const shape = (id: string) => ({ id, type: 'shape', shapeType: 'rect', ...box }) as PptxElement;
const group = (id: string, children: PptxElement[], extra = {}) =>
	({ id, type: 'group', ...box, children, ...extra }) as PptxElement;
const part = (id: string, inkStrokes?: unknown[]) =>
	({ id, type: 'contentPart', ...box, inkStrokes }) as PptxElement;

describe('deleteSlideInk', () => {
	it('deletes drawings and ink parts, and keeps everything else as it was', () => {
		const kept = shape('s');
		const other = part('foreign');
		const elements = [ink('i'), kept, part('p', [{ path: 'M 0 0 L 1 1' }]), other];
		const result = deleteSlideInk(elements)!;
		expect(result).toHaveLength(2);
		expect(result[0]).toBe(kept);
		expect(result[1]).toBe(other);
		expect(elements).toHaveLength(4);
	});

	it('reaches into groups and drops the ones it empties', () => {
		const untouched = group('g3', [shape('c')]);
		const result = deleteSlideInk([
			group('g1', [ink('a'), shape('b')]),
			group('g2', [group('g2a', [ink('d')])]),
			untouched,
		])!;
		expect(result.map(({ id }) => id)).toEqual(['g1', 'g3']);
		expect((result[0] as { children: PptxElement[] }).children.map(({ id }) => id)).toEqual(['b']);
		expect(result[1]).toBe(untouched);
	});

	it('leaves the ink of a layout or master alone when a room slide carries it', () => {
		const inherited = [ink('layout-1'), group('master-2', [ink('master-2-1')])];
		expect(hasDeletableInk(inherited)).toBe(false);
		expect(deleteSlideInk([...inherited, ink('own')])).toEqual(inherited);
	});

	it('keeps locked ink, and has nothing to do when that is all', () => {
		const locks = { locks: { noSelect: true } };
		const locked = [ink('i', locks), group('g', [ink('a')], locks)];
		expect(hasDeletableInk(locked)).toBe(false);
		expect(deleteSlideInk(locked)).toBeUndefined();
		expect(deleteSlideInk([...locked, ink('free')])).toEqual(locked);
		expect(deleteSlideInk([])).toBeUndefined();
	});
});

/** An entrance effect of the shape with id 7: the ink of the fixture's first slide. */
const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="7"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
const groupStart =
	'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="762000" y="508000"/><a:ext cx="6350000" cy="2621000"/><a:chOff x="762000" y="508000"/><a:chExt cx="6350000" cy="2621000"/></a:xfrm></p:grpSpPr>';

it.each(['on the slide', 'in a group'])(
	'takes animated ink %s out of the file with its strokes, and an undo puts it back',
	async (place) => {
		const fixture = new URL('../../__tests__/fixtures/e2e/ink-contentpart.pptx', import.meta.url);
		const source = await JSZip.loadAsync(await readFile(fixture));
		const slide = 'ppt/slides/slide1.xml';
		let xml = await source.file(slide)!.async('string');
		xml = xml.replace('</p:clrMapOvr>', `</p:clrMapOvr>${timing}`);
		if (place === 'in a group') {
			xml = xml
				.replace('</p:grpSpPr><p:sp>', `</p:grpSpPr>${groupStart}<p:sp>`)
				.replace(
					'</mc:AlternateContent></p:spTree>',
					'</mc:AlternateContent></p:grpSp></p:spTree>',
				);
		}
		source.file(slide, xml);
		const handler = new PptxHandler();
		const { slides } = await handler.load(await source.generateAsync({ type: 'arraybuffer' }));
		const save = async (next: typeof slides) => {
			const zip = await JSZip.loadAsync(await handler.save(next));
			const ink = Object.keys(zip.files).filter((name) => name.startsWith('ppt/ink/ink'));
			return { ink, xml: await zip.file(slide)!.async('string'), zip };
		};

		const cleared = await save(
			slides.map((each) => ({
				...each,
				elements: deleteSlideInk(each.elements) ?? each.elements,
			})),
		);
		expect(cleared.ink).toEqual([]);
		expect(cleared.xml).not.toMatch(/contentPart|spid="7"/u);
		expect(cleared.xml.includes('<p:grpSp>')).toBe(place === 'in a group');
		const types = await cleared.zip.file('[Content_Types].xml')!.async('string');
		expect(types).not.toContain('/ppt/ink/');

		const undone = await save(slides);
		expect(undone.ink).toHaveLength(2);
		expect(undone.xml).toMatch(/contentPart[\s\S]*spid="7"/u);
	},
);
