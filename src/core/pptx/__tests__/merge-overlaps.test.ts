import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { SnapshotMergeResult } from '../../opc/merge-snapshots';
import type { MergeOverlap, MergeSide } from '../../text/merge-overlap';
import { NS } from '../../xml/namespaces';
import { mergePptxSnapshots } from '../merge-snapshots';

const shape = (id: number, name: string, text: string, x = 0, properties = '') =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="9" cy="9"/></a:xfrm>${properties}</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
const animated = (id: number) =>
	`<p:timing><p:tnLst><p:par><p:spTgt spid="${id}"/></p:par></p:tnLst></p:timing>`;
const rel = (id: string, type: string, target: string) =>
	`<Relationship Id="${id}" Type="${NS.r}/${type}" Target="${target}"/>`;
const rels = (...list: string[]) =>
	`<Relationships xmlns="${NS.rels}">${list.join('')}</Relationships>`;

/** Two slides whose part names are in the opposite order of the show. */
async function pptx(shapes: string, timing = '') {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${NS.contentTypes}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
	);
	zip.file('_rels/.rels', rels(rel('rId1', 'officeDocument', 'ppt/presentation.xml')));
	zip.file(
		'ppt/presentation.xml',
		`<p:presentation xmlns:p="${NS.p}" xmlns:r="${NS.r}"><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId1"/></p:sldIdLst></p:presentation>`,
	);
	zip.file(
		'ppt/_rels/presentation.xml.rels',
		rels(rel('rId1', 'slide', 'slides/slide1.xml'), rel('rId2', 'slide', 'slides/slide2.xml')),
	);
	const slide = (content: string, after = '') =>
		`<p:sld xmlns:p="${NS.p}" xmlns:a="${NS.a}"><p:cSld><p:spTree>${content}</p:spTree></p:cSld>${after}</p:sld>`;
	zip.file('ppt/slides/slide1.xml', slide(shapes, timing));
	zip.file('ppt/slides/slide2.xml', slide(shape(2, 'Other', 'Other')));
	return zip.generateAsync({ type: 'uint8array' });
}
type Files = readonly [Uint8Array, Uint8Array, Uint8Array];
function overlapsOf(result: SnapshotMergeResult): readonly MergeOverlap[] {
	if (result.status !== 'unresolved') throw new Error('Expected overlaps');
	expect(result.overlaps, result.issues.join('\n')).toBeDefined();
	return result.overlaps!;
}
const choose = async (files: Files, ...sides: MergeSide[]) => {
	const overlaps = overlapsOf(await mergePptxSnapshots(...files));
	expect(overlaps).toHaveLength(sides.length);
	return mergePptxSnapshots(...files, {
		choices: Object.fromEntries(overlaps.map(({ id }, at) => [id, sides[at]!])),
	});
};
async function xmlOf(result: SnapshotMergeResult) {
	if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
	return (await JSZip.loadAsync(result.bytes)).file('ppt/slides/slide1.xml')!.async('string');
}

describe('choosing a version for each overlap of a presentation', () => {
	it('names text and position by the slide in the show and the shape, and applies both', async () => {
		const files: Files = [
			await pptx(shape(2, 'Title 1', 'Title')),
			await pptx(shape(2, 'Title 1', 'Mine', 5)),
			await pptx(shape(2, 'Title 1', 'Theirs', 7)),
		];
		expect(overlapsOf(await mergePptxSnapshots(...files))).toMatchObject([
			{ where: 'Slide 2, Title 1, position and size', mine: { details: ['xfrm/off x=5 y=0'] } },
			{
				where: 'Slide 2, Title 1, paragraph 1',
				base: { text: 'Title' },
				mine: { text: 'Mine' },
				theirs: { text: 'Theirs' },
			},
		]);
		const xml = await xmlOf(await choose(files, 'theirs', 'mine'));
		expect(xml).toContain('x="7"');
		expect(xml).toContain('Mine');
		expect(xml).not.toContain('Theirs');
	});

	it.each([
		['mine', false],
		['theirs', true],
	] as const)('asks about a shape one removed and the other changed: %s', async (side, kept) => {
		const rest = shape(3, 'Body', 'Body');
		const files: Files = [
			await pptx(shape(2, 'Title 1', 'Title') + rest),
			await pptx(rest),
			await pptx(shape(2, 'Title 1', 'Edited') + rest),
		];
		expect(overlapsOf(await mergePptxSnapshots(...files))).toMatchObject([
			{ kind: 'removed', where: 'Slide 2, Title 1', mine: null, theirs: { text: 'Edited' } },
		]);
		expect((await xmlOf(await choose(files, side))).includes('Edited')).toBe(kept);
	});

	it('asks which of two new shapes with one id to take', async () => {
		const first = shape(2, 'Title 1', 'Title');
		const files: Files = [
			await pptx(first),
			await pptx(first + shape(3, 'Box', 'Mine')),
			await pptx(first + shape(3, 'Label', 'Theirs')),
		];
		expect(overlapsOf(await mergePptxSnapshots(...files))[0]).toMatchObject({
			kind: 'added',
			base: null,
		});
		const xml = await xmlOf(await choose(files, 'theirs'));
		expect(xml).toContain('Label');
		expect(xml).not.toContain('Box');
	});

	it('refuses to remove a shape that a new animation needs', async () => {
		const rest = shape(3, 'Body', 'Body');
		const files: Files = [
			await pptx(shape(2, 'Title 1', 'Title') + rest),
			await pptx(shape(2, 'Title 1', 'Mine') + rest, animated(2)),
			await pptx(rest),
		];
		expect(await xmlOf(await choose(files, 'mine'))).toContain('spid="2"');
		const refused = await choose(files, 'theirs');
		expect(refused.status === 'unresolved' && refused.issues.join()).toContain(
			'shape 2 is missing',
		);
		expect(refused).not.toHaveProperty('overlaps');
	});

	it('offers whole files only when two changes of the presentation part collide', async () => {
		const files = await Promise.all(
			(['Title', 'Mine', 'Theirs'] as const).map(async (text, at) => {
				const zip = await JSZip.loadAsync(await pptx(shape(2, 'Title 1', text)));
				zip.file('ppt/presProps.xml', `<p:presentationPr xmlns:p="${NS.p}" at="${at}"/>`);
				return zip.generateAsync({ type: 'uint8array' });
			}),
		);
		const result = await mergePptxSnapshots(...(files as unknown as Files));
		expect(result.status).toBe('unresolved');
		expect(result).not.toHaveProperty('overlaps');
	});

	it('does not offer a removed shape whose text is in a new one', async () => {
		const rest = shape(3, 'Body', 'Body');
		const result = await mergePptxSnapshots(
			await pptx(shape(2, 'Title 1', 'Quarterly results') + rest),
			await pptx(rest + shape(9, 'Title 8', 'Quarterly results')),
			await pptx(shape(2, 'Title 1', 'Quarterly results edited') + rest),
		);
		expect(result.status).toBe('unresolved');
		expect(result).not.toHaveProperty('overlaps');
	});
});
