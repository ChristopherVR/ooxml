/**
 * A deck's macros are decided from parsed values (character references resolved, as PowerPoint
 * reads them), a main content type compares as a media type, and a deck saved once as `.pptx`
 * never carries its project as a stray part afterwards.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { SYNTHETIC_PROJECT } from '../../../opc/__fixtures__/vba-packages';
import { inspectVbaPackageBytes } from '../../../opc/vba';
import { PptxHandler } from '../../index';

const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
const PPTM = 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';

const fixture = fileURLToPath(new URL('../fixtures/e2e/linked-textbox.pptx', import.meta.url));
const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(edit: (zip: JSZip) => unknown): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	await edit(zip);
	return zip.generateAsync({ type: 'uint8array' });
}

const replaceIn = async (zip: JSZip, item: string, from: string, to: string) =>
	zip.file(item, (await zip.file(item)!.async('string')).replace(from, to));

const relateProject = (zip: JSZip, type: string, target: string) =>
	replaceIn(
		zip,
		'ppt/_rels/presentation.xml.rels',
		'</Relationships>',
		`<Relationship Id="rId900" Type="${type}" Target="${target}"/></Relationships>`,
	);

async function load(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(bytes));
	return { handler, data };
}

describe('pptx VBA main part', () => {
	it('sees a project spelled with character references and never saves it as runnable', async () => {
		const bytes = await deck(async (zip) => {
			zip.file('ppt/media/evil.dat', SYNTHETIC_PROJECT);
			await relateProject(
				zip,
				'http://schemas.microsoft.com/office/2006/relationships/vba&#80;roject',
				'media/evil.dat',
			);
			await replaceIn(
				zip,
				'[Content_Types].xml',
				'</Types>',
				'<Default Extension="dat" ContentType="application/vnd.ms-office.vba&#80;roject"/></Types>',
			);
		});
		const { handler, data } = await load(bytes);
		expect(data.vba).toMatchObject({ hasProject: true, trusted: false, suspicious: true });
		for (const outputFormat of [undefined, 'pptm'] as const) {
			const saved = await handler.save(data.slides, outputFormat ? { outputFormat } : {});
			expect(await inspectVbaPackageBytes(saved)).toMatchObject({
				hasProject: false,
				hasMacros: false,
			});
			expect((await JSZip.loadAsync(saved)).file('ppt/media/evil.dat')).toBeNull();
		}
	});

	it('keeps the project of a lower-cased .pptm and saves without it on request', async () => {
		const bytes = await deck(async (zip) => {
			zip.file('ppt/vbaProject.bin', SYNTHETIC_PROJECT);
			await relateProject(zip, VBA_REL, 'vbaProject.bin');
			await replaceIn(
				zip,
				'[Content_Types].xml',
				'</Types>',
				'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
			);
			await replaceIn(zip, '[Content_Types].xml', PPTX, PPTM.toLowerCase());
		});
		const { handler, data } = await load(bytes);
		expect(data.vba?.trusted).toBe(true);
		expect((await inspectVbaPackageBytes(await handler.save(data.slides))).trusted).toBe(true);
		const removed = await inspectVbaPackageBytes(
			await handler.save(data.slides, { vbaProject: null }),
		);
		expect(removed).toMatchObject({ hasProject: false, macroEnabled: false });
	});

	it('never writes the project into a deck once saved as .pptx', async () => {
		const pptm = await deck(async (zip) => {
			zip.file('ppt/vbaProject.bin', SYNTHETIC_PROJECT);
			await relateProject(zip, VBA_REL, 'vbaProject.bin');
			await replaceIn(
				zip,
				'[Content_Types].xml',
				'</Types>',
				'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
			);
			await replaceIn(zip, '[Content_Types].xml', PPTX, PPTM);
		});
		const { handler, data } = await load(pptm);
		const pptx = await handler.save(data.slides, { outputFormat: 'pptx' });
		expect((await JSZip.loadAsync(pptx)).file('ppt/vbaProject.bin')).toBeNull();
		const later = await handler.save(data.slides);
		expect(await inspectVbaPackageBytes(later)).toMatchObject({ hasMacros: false });
		expect((await JSZip.loadAsync(later)).file('ppt/vbaProject.bin')).toBeNull();
		// The deck keeps its project for a later macro-enabled save.
		const again = await inspectVbaPackageBytes(
			await handler.save(data.slides, { outputFormat: 'pptm' }),
		);
		expect(again).toMatchObject({ hasProject: true, trusted: true });
	});
});
