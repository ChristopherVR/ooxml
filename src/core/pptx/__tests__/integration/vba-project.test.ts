/**
 * The VBA project of a deck: described on load (`data.vba`), kept byte for byte and never run,
 * and replaced, added or removed through the `vbaProject` save option, which uses the shared
 * `opc/vba` transform. A project the content type does not declare is never saved as runnable.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { OTHER_PROJECT, SYNTHETIC_PROJECT } from '../../../opc/__fixtures__/vba-packages';
import { officePackageExtension } from '../../../opc/vba';
import { PptxHandler } from '../../index';

const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
const PPTM = 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml';
const PPSM = 'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const SIG_REL = 'http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile';

const fixture = fileURLToPath(new URL('../fixtures/e2e/linked-textbox.pptx', import.meta.url));
const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function load(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(bytes));
	return { handler, data };
}

async function unzip(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		zip,
		text: (name: string) => zip.file(name)!.async('string'),
		bytes: (name: string) => zip.file(name)?.async('uint8array'),
	};
}

/** The fixture with a related, signed project; `macroType` false leaves the .pptx type. */
async function withProject(macroType = true): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/vbaProject.bin', SYNTHETIC_PROJECT);
	zip.file('ppt/vbaProjectSignatureAgile.bin', Uint8Array.of(0x30, 0x82));
	zip.file(
		'ppt/_rels/vbaProject.bin.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${SIG_REL}" Target="vbaProjectSignatureAgile.bin"/></Relationships>`,
	);
	const rels = await zip.file('ppt/_rels/presentation.xml.rels')!.async('string');
	zip.file(
		'ppt/_rels/presentation.xml.rels',
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rId900" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`,
		),
	);
	let types = (await zip.file('[Content_Types].xml')!.async('string')).replace(
		'</Types>',
		'<Override PartName="/ppt/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/ppt/vbaProjectSignatureAgile.bin" ContentType="application/vnd.ms-office.vbaProjectSignatureAgile"/></Types>',
	);
	if (macroType) types = types.replace(PPTX, PPTM);
	zip.file('[Content_Types].xml', types);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('pptx VBA projects', () => {
	it('describes a loaded project and keeps it, with its signature, on save', async () => {
		const { handler, data } = await load(await withProject());
		expect(data.hasMacros).toBe(true);
		expect(data.vba).toMatchObject({
			hasProject: true,
			partName: 'ppt/vbaProject.bin',
			signed: true,
			suspicious: false,
		});
		expect(handler.getVbaProject()).toEqual(SYNTHETIC_PROJECT);
		const saved = await unzip(await handler.save(data.slides));
		expect(await saved.bytes('ppt/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		expect(await saved.bytes('ppt/vbaProjectSignatureAgile.bin')).toBeDefined();
		expect(await saved.text('[Content_Types].xml')).toContain(PPTM);
	});

	it('adds a project to a .pptx, saving a .pptm PowerPoint recognises', async () => {
		const { handler, data } = await load(new Uint8Array(readFileSync(fixture)));
		expect(data.vba).toBeUndefined();
		const bytes = await handler.save(data.slides, { vbaProject: SYNTHETIC_PROJECT });
		expect(await officePackageExtension(bytes)).toBe('pptm');
		const saved = await unzip(bytes);
		const types = await saved.text('[Content_Types].xml');
		expect(types).toContain(`<Override PartName="/ppt/presentation.xml" ContentType="${PPTM}"/>`);
		expect(types).toContain('application/vnd.ms-office.vbaProject');
		expect(await saved.text('ppt/_rels/presentation.xml.rels')).toContain(VBA_REL);
		expect(await saved.bytes('ppt/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		expect(handler.getVbaProject()).toEqual(SYNTHETIC_PROJECT);
		// A later save keeps what this one wrote.
		const again = await unzip(await handler.save(data.slides));
		expect(await again.bytes('ppt/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		const reloaded = await load(bytes);
		expect(reloaded.data.vba).toMatchObject({ hasProject: true, macroEnabled: true });
	});

	it('makes a slide show macro-enabled in its own kind', async () => {
		const { handler, data } = await load(new Uint8Array(readFileSync(fixture)));
		const bytes = await handler.save(data.slides, {
			outputFormat: 'ppsx',
			vbaProject: SYNTHETIC_PROJECT,
		});
		expect(await officePackageExtension(bytes)).toBe('ppsm');
		expect(await (await unzip(bytes)).text('[Content_Types].xml')).toContain(PPSM);
	});

	it('replaces a project and drops its signature', async () => {
		const { handler, data } = await load(await withProject());
		const saved = await unzip(await handler.save(data.slides, { vbaProject: OTHER_PROJECT }));
		expect(handler.getCompatibilityWarnings()).toEqual(
			expect.arrayContaining([
				expect.objectContaining({
					code: 'VBA_SIGNATURES_REMOVED',
					severity: 'warning',
					scope: 'save',
				}),
				expect.objectContaining({ code: 'VBA_PROJECT_REPLACED', scope: 'save' }),
			]),
		);
		expect(await saved.bytes('ppt/vbaProject.bin')).toEqual(OTHER_PROJECT);
		expect(saved.zip.file('ppt/vbaProjectSignatureAgile.bin')).toBeNull();
		expect(saved.zip.file('ppt/_rels/vbaProject.bin.rels')).toBeNull();
	});

	it('removes a project, saving a .pptx', async () => {
		const { handler, data } = await load(await withProject());
		const bytes = await handler.save(data.slides, { vbaProject: null });
		expect(await officePackageExtension(bytes)).toBe('pptx');
		const saved = await unzip(bytes);
		expect(saved.zip.file('ppt/vbaProject.bin')).toBeNull();
		expect(await saved.text('ppt/_rels/presentation.xml.rels')).not.toContain(VBA_REL);
		expect(handler.getVbaProject()).toBeUndefined();
		// The next save does not bring it back.
		const again = await unzip(await handler.save(data.slides));
		expect(again.zip.file('ppt/vbaProject.bin')).toBeNull();
	});

	it('never saves a project its content type does not declare, even as .pptm', async () => {
		const { handler, data } = await load(await withProject(false));
		expect(data.vba).toMatchObject({ hasProject: true, suspicious: true });
		expect(data.hasMacros).toBeUndefined();
		const saved = await unzip(await handler.save(data.slides, { outputFormat: 'pptm' }));
		expect(saved.zip.file('ppt/vbaProject.bin')).toBeNull();
		expect(await saved.text('ppt/_rels/presentation.xml.rels')).not.toContain(VBA_REL);
	});

	it('never saves a project under another part name its content type does not declare', async () => {
		const zip = await JSZip.loadAsync(readFileSync(fixture));
		zip.file('ppt/macros.dat', SYNTHETIC_PROJECT);
		const rels = await zip.file('ppt/_rels/presentation.xml.rels')!.async('string');
		zip.file(
			'ppt/_rels/presentation.xml.rels',
			rels.replace(
				'</Relationships>',
				`<Relationship Id="rId900" Type="${VBA_REL}" Target="macros.dat"/></Relationships>`,
			),
		);
		const { handler, data } = await load(await zip.generateAsync({ type: 'uint8array' }));
		expect(data.vba).toMatchObject({ hasProject: true, trusted: false, suspicious: true });
		const saved = await unzip(await handler.save(data.slides, { outputFormat: 'pptm' }));
		expect(saved.zip.file('ppt/macros.dat')).toBeNull();
		expect(await saved.text('ppt/_rels/presentation.xml.rels')).not.toContain(VBA_REL);
	});

	it('saves a macro-free format without the project, and keeps it for a later save', async () => {
		const { handler, data } = await load(await withProject());
		const plain = await handler.save(data.slides, { outputFormat: 'pptx' });
		expect(await officePackageExtension(plain)).toBe('pptx');
		expect((await unzip(plain)).zip.file('ppt/vbaProject.bin')).toBeNull();
		expect(handler.getCompatibilityWarnings().map((warning) => warning.code)).toContain(
			'VBA_PROJECT_REMOVED',
		);
		const show = await handler.save(data.slides, { outputFormat: 'ppsx' });
		expect((await unzip(show)).zip.file('ppt/vbaProject.bin')).toBeNull();
		const again = await handler.save(data.slides, { outputFormat: 'pptm' });
		expect(await officePackageExtension(again)).toBe('pptm');
		expect(await (await unzip(again)).bytes('ppt/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
	});
});
