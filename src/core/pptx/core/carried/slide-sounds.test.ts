import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { parseRelationships } from '../../../opc/relationships';
import type { PptxSlide, XmlObject } from '../types';
import { placeSlideSounds, slideSoundIds } from './slide-sounds';

const AUDIO = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio';
const LAYOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
const RELS = 'ppt/slides/_rels/slide1.xml.rels';

const playing = (id: string): XmlObject => ({
	'p:cMediaNode': { 'p:tgtEl': { 'p:sndTgt': { '@_r:embed': id } } },
});
/** A slide whose first effect plays `rId2`, and whose transition plays `rId3`. */
const slide = (): PptxSlide =>
	({
		id: 'ppt/slides/slide1.xml',
		rId: 'rId2',
		slideNumber: 1,
		elements: [],
		transition: { type: 'fade', soundRId: 'rId3', soundPath: 'ppt/media/other.wav' },
		nativeAnimations: [{ targetId: 'a', soundRId: 'rId2' }],
		rawTiming: {
			'p:cTn': { '@_id': '1', 'p:subTnLst': { 'p:audio': playing('rId2') }, 'p:set': { a: 'b' } },
		},
	}) as unknown as PptxSlide;

function file(): JSZip {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
	);
	zip.file(
		RELS,
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${LAYOUT}" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`,
	);
	return zip;
}
const sound = (...bytes: number[]) => ({ name: 'ppt/media/a.wav', bytes: new Uint8Array(bytes) });

describe('the sounds a slide plays itself', () => {
	it('finds those of the transition and of the animations', () => {
		expect([...slideSoundIds(slide())]).toStrictEqual(['rId3', 'rId2']);
	});

	it('puts them into the file under ids that are free there', async () => {
		const zip = file();
		const copy = slide();
		const { rawTiming } = copy;
		const lost = await placeSlideSounds(
			zip,
			copy,
			new Map([
				['rId2', sound(1, 2)],
				['rId3', sound(3)],
			]),
		);

		expect(lost).toBeFalsy();
		const relationships = parseRelationships(await zip.file(RELS)!.async('string'));
		expect(relationships.get('rId2')!.type).toBe(LAYOUT);
		const [played] = [...slideSoundIds({ ...copy, transition: undefined } as PptxSlide)];
		expect(relationships.get(played!)).toMatchObject({ type: AUDIO, mode: 'Internal' });
		expect(copy.nativeAnimations![0]!.soundRId).toBe(played);
		expect(relationships.get(copy.transition!.soundRId!)!.type).toBe(AUDIO);
		expect(await zip.file(copy.transition!.soundPath!)!.async('uint8array')).toStrictEqual(
			new Uint8Array([3]),
		);
		// The room still has the ids it had.
		expect(JSON.stringify(rawTiming)).toContain('"rId2"');
	});

	it('leaves nothing in the slide that would play a sound nobody has', async () => {
		const zip = file();
		const copy = slide();

		expect(
			await placeSlideSounds(
				zip,
				copy,
				new Map([
					['rId2', undefined],
					['rId3', { name: 'ppt/media/a.exe', bytes: new Uint8Array([1]) }],
				]),
			),
		).toBeTruthy();
		expect(slideSoundIds(copy).size).toBe(0);
		expect(copy.rawTiming).toStrictEqual({ 'p:cTn': { '@_id': '1', 'p:set': { a: 'b' } } });
		expect(Object.keys(zip.files).filter((name) => name.startsWith('ppt/media/'))).toStrictEqual(
			[],
		);
	});
});
