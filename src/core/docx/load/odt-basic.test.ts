import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { listOpenDocumentBasicModules } from '../../vba/run/basic-project';
import { buildBasicDocument } from '../../vba/test-support/basic-package';
import { loadDocument } from './detect';

it('keeps the original ODT Basic catalog private and out of the converted DOCX model', async () => {
	const input = await buildBasicDocument();
	const loaded = await loadDocument(input);
	expect(loaded.requiresConversionCopy).toBe(true);
	expect(loaded.requiresMacroCopy).toBe(true);
	expect(loaded.model.warnings).toContainEqual(expect.stringMatching(/omits the original Basic/));
	expect(structuredClone(loaded.model)).toEqual(loaded.model);
	expect(JSON.stringify(loaded)).not.toContain('Greet');
	const first = loaded.basicSource!();
	expect(first).toEqual(input);
	first.fill(0);
	input.fill(0);
	expect(await listOpenDocumentBasicModules(loaded.basicSource!(), 'text')).toEqual([
		{ library: 'Standard', name: 'Entry' },
		{ library: 'Reports', name: 'Helpers' },
	]);
	const docx = await JSZip.loadAsync(await loaded.save());
	expect(docx.file('word/document.xml')).not.toBeNull();
	expect(docx.file('word/vbaProject.bin')).toBeNull();
	expect(docx.file(/^Basic\//)).toEqual([]);
});

it.each(['absent', 'signed', 'linked', 'protected', 'invalid'])(
	'opens text without retaining a %s Basic catalog',
	async (mode) => {
		const zip = await JSZip.loadAsync(await buildBasicDocument());
		const path = 'Basic/script-lc.xml';
		if (mode === 'absent') zip.remove('Basic/');
		if (mode === 'signed') zip.file('META-INF/macrosignatures.xml', 'signature');
		if (mode === 'linked')
			zip.file(
				path,
				(await zip.file(path)!.async('string')).replaceAll('link="false"', 'link="true"'),
			);
		if (mode === 'protected') {
			for (const entry of zip.file(/script-lb\.xml$/))
				zip.file(
					entry.name,
					(await entry.async('string')).replace(
						'passwordprotected="false"',
						'passwordprotected="true"',
					),
				);
		}
		if (mode === 'invalid') zip.file(path, 'not a catalog');
		const loaded = await loadDocument(await zip.generateAsync({ type: 'uint8array' }));
		expect(loaded.basicSource).toBeUndefined();
		expect(loaded.model.blocks).toMatchObject([{ runs: [{ text: 'Hello' }] }]);
	},
);
