/** Elements that one person of a room pastes from another file reach the others with their parts. */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { afterEach, expect, it } from 'vitest';
import * as Y from 'yjs';

import { findSharedOwnedParts } from '../../../opc/part-ownership';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import { asDoc, factories, joinRoom } from '../../__tests__/helpers/package-collaboration';
import { MAX_CARRIED_LENGTH, writeCarried } from '../../core/carried/format';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { type RemoteValueRejection, sanitizeRemoteElement } from './collaboration-remote-values';
import { readSlidesFromYDoc } from './collaboration-sync';

const FIXTURES = path.resolve(__dirname, '../../__tests__/fixtures');
const CHARTS = 'e2e/chart-data-fidelity.pptx';
const DIAGRAMS = 'corpus/smartart-chart-table-mix.pptx';
const TYPES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function open(name: string) {
	const bytes = Uint8Array.from(readFileSync(path.join(FIXTURES, name)));
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.buffer);
	return { handler, slides, zip: await JSZip.loadAsync(bytes) };
}

const docs: Y.Doc[] = [];
const room = (): Y.Doc => {
	const doc = new Y.Doc();
	docs.push(doc);
	return doc;
};
afterEach(() => {
	for (const doc of docs.splice(0)) doc.destroy();
});

const pastedOf = (slides: readonly PptxSlide[]) =>
	slides[0]!.elements.find(({ id }) => id === 'pasted')!;

/** The one chart on the first slide of a saved deck. */
async function chartOf(zip: JSZip): Promise<string> {
	const slide = 'ppt/slides/slide1.xml';
	const xml = await zip.file(slide)!.async('string');
	const rels = parseRelationships(await zip.file(relationshipsPartFor(slide))!.async('string'));
	const id = /<c:chart [^>]*r:id="([^"]+)"/u.exec(xml)![1]!;
	expect(await findSharedOwnedParts(zip)).toStrictEqual([]);
	return zip.file(resolvePartPath(slide, rels.get(id)!.target))!.async('string');
}

it('gives everyone in the room the chart another person pasted from another file', async () => {
	const other = await open(CHARTS);
	const chart = other.slides[0]!.elements.find(({ type }) => type === 'chart')!;
	const original = await chartOf(other.zip);
	const owner = await open(DIAGRAMS);
	const peer = await open(DIAGRAMS);
	const doc = room();
	const join = room();

	const source = other.handler.copySource()!;
	const { elements } = await owner.handler.adoptElements([chart], source);
	owner.slides[0]!.elements.push({ ...elements[0]!, id: 'pasted' });
	const { slides } = joinRoom(owner.slides, doc, join);
	expect(pastedOf(slides).carriedParts).toBe(elements[0]!.carriedParts);

	expect(await chartOf(await JSZip.loadAsync(await peer.handler.save(slides)))).toBe(original);
	// The room keeps the text: whoever saves next needs it as well.
	expect(pastedOf(slides).carriedParts).toBe(elements[0]!.carriedParts);
	const own = readSlidesFromYDoc(asDoc(doc));
	expect(await chartOf(await JSZip.loadAsync(await owner.handler.save(own)))).toBe(original);

	// The other person changes a number; both files get it, and the owner saves twice.
	const edited = readSlidesFromYDoc(asDoc(join));
	const pasted = pastedOf(edited);
	if (pasted.type !== 'chart') throw new Error('no chart');
	pasted.chartData!.series[0]!.values[0] = 31415926;
	reconcileSlidesInYDoc(edited, asDoc(join), factories);
	Y.applyUpdate(doc, Y.encodeStateAsUpdate(join));
	for (const { handler } of [owner, peer, owner]) {
		const zip = await JSZip.loadAsync(await handler.save(readSlidesFromYDoc(asDoc(doc))));
		expect(await chartOf(zip)).toContain('31415926');
	}
}, 30_000);

const shape = (fields: Record<string, unknown>): PptxElement =>
	({
		id: 'pasted',
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		...fields,
	}) as unknown as PptxElement;

it.each([
	['a number', 5],
	['other text', 'hello'],
	['too much text', `{"v":1,${' '.repeat(MAX_CARRIED_LENGTH)}`],
])('refuses %s as carried parts', (_name, carriedParts) => {
	const element = shape({ carriedParts }) as unknown as Record<string, unknown>;
	const rejected: RemoteValueRejection[] = [];
	expect(sanitizeRemoteElement(element, rejected)).toBe(true);
	expect(element.carriedParts).toBeUndefined();
	expect(rejected).toMatchObject([{ elementId: 'pasted', field: 'carriedParts' }]);
});

it('saves neither a program that carried parts lead to nor an id without a part', async () => {
	const { handler, slides } = await open(DIAGRAMS);
	const link = (id: string, target: string) => ({ id, type: `${TYPES}/hyperlink`, target });
	const hyperlink = (id: string) => ({ 'a:rPr': { 'a:hlinkClick': { '@_r:id': id } } });
	slides[0]!.elements.push(
		shape({
			relationshipSourcePath: 'carried/0123456789abcdef/source.xml',
			carriedParts: writeCarried(
				{
					v: 1,
					relations: [{ id: 'rId3', type: `${TYPES}/slideMaster`, part: 'carried/a/master.xml' }],
					links: [link('rId1', 'https://example.test/'), link('rId2', 'file:///C:/tool.exe')],
				},
				[{ part: 'carried/a/master.xml', type: `${TYPES}/slideMaster`, data: 'PGEvPg==' }],
			),
			rawXml: {
				'p:nvSpPr': {
					'p:cNvPr': { '@_id': '9', '@_name': 'Shape' },
					'p:cNvSpPr': {},
					'p:nvPr': {},
				},
				'p:spPr': { 'a:prstGeom': { '@_prst': 'rect', 'a:avLst': {} } },
				'p:txBody': {
					'a:bodyPr': {},
					'a:p': {
						'a:r': ['rId1', 'rId2', 'rId3'].map((id) => ({ ...hyperlink(id), 'a:t': id })),
					},
				},
			},
		}),
	);
	const { slides: shared } = joinRoom(slides, room(), room());
	const zip = await JSZip.loadAsync(await handler.save(shared));
	const slide = 'ppt/slides/slide1.xml';
	const xml = await zip.file(slide)!.async('string');
	const text = await zip.file(relationshipsPartFor(slide))!.async('string');
	const rels = parseRelationships(text);
	expect(text).not.toContain('tool.exe');
	expect(text).not.toContain('slideMaster');
	for (const [, id] of xml.matchAll(/\sr:[a-z]+="([^"]+)"/gu)) expect(rels.has(id!)).toBe(true);
});
