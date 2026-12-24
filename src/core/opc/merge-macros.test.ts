import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	OTHER_PROJECT,
	SYNTHETIC_PROJECT,
	vbaPackageParts,
	type SignatureKind,
} from './__fixtures__/vba-packages';
import { mergeMacros, withMacrosOf } from './merge-macros';
import { parseRelationships } from './relationships';
import { macroMergeIssue } from './vba-merge';

const DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const RIBBON = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility';
const ribbon = (label: string) =>
	`<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab id="t" label="${label}"/></tabs></ribbon></customUI>`;

async function docm(
	project: Uint8Array | undefined,
	options: { label?: string; signatures?: SignatureKind[]; body?: string } = {},
) {
	const zip = new JSZip();
	const parts = vbaPackageParts({
		mainPart: 'word/document.xml',
		mainType: DOCM,
		...(project ? { project } : {}),
		...(options.signatures ? { signatures: options.signatures } : {}),
	});
	for (const [name, data] of parts) zip.file(name, data);
	if (options.body) zip.file('word/document.xml', `<root>${options.body}</root>`);
	if (options.label) {
		zip.file('customUI/customUI14.xml', ribbon(options.label));
		zip.file(
			'_rels/.rels',
			(parts.get('_rels/.rels') as string).replace(
				'</Relationships>',
				`<Relationship Id="rId2" Type="${RIBBON}" Target="customUI/customUI14.xml"/></Relationships>`,
			),
		);
	}
	return zip.generateAsync({ type: 'uint8array' });
}
const read = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const rels = parseRelationships(await zip.file('word/_rels/document.xml.rels')!.async('string'));
	return {
		names: Object.keys(zip.files),
		project: await zip.file('word/vbaProject.bin')?.async('uint8array'),
		isRelated: [...rels.values()].some(({ type }) => type.endsWith('/vbaProject')),
		ribbon: await zip.file('customUI/customUI14.xml')?.async('string'),
	};
};

describe('the macros and ribbon of three versions', () => {
	it('takes a change that only one version made', async () => {
		const base = await docm(SYNTHETIC_PROJECT);
		const edited = await docm(OTHER_PROJECT);
		expect((await mergeMacros([base, edited, base])).source).toBe(edited);
		expect((await mergeMacros([base, base, edited])).source).toBe(edited);
		expect(await mergeMacros([base, base, edited])).not.toHaveProperty('overlap');
	});

	it('asks for one version of two projects, and puts it in with its signatures', async () => {
		const files = [
			await docm(SYNTHETIC_PROJECT),
			await docm(OTHER_PROJECT, { signatures: ['agile'] }),
			await docm(Uint8Array.of(...SYNTHETIC_PROJECT, 4), { signatures: ['v3'] }),
		] as const;
		const open = await mergeMacros(files);
		expect(open).toMatchObject({ isOpen: true, overlap: { where: 'Macros', kind: 'edited' } });
		const { id } = open.overlap!;
		for (const side of ['mine', 'theirs'] as const) {
			const { source, isOpen } = await mergeMacros(files, { [id]: side });
			expect(isOpen).toBeUndefined();
			expect(source).toBe(files[side === 'mine' ? 1 : 2]);
			const merged = await withMacrosOf(files[side === 'mine' ? 2 : 1], source!);
			const { names, isRelated } = await read(merged);
			expect(isRelated).toBe(true);
			expect(names.includes('word/vbaProjectSignatureAgile.bin')).toBe(side === 'mine');
			expect(names.includes('word/vbaProjectSignatureV3.bin')).toBe(side === 'theirs');
			expect(await macroMergeIssue(...files, merged, undefined, source)).toBeUndefined();
			// Without the choice the same package is refused.
			expect(await macroMergeIssue(...files, merged)).toBeDefined();
		}
	});

	it('asks before it drops a ribbon that one version does not have any more', async () => {
		const files = [
			await docm(SYNTHETIC_PROJECT, { label: 'Tools' }),
			await docm(SYNTHETIC_PROJECT),
			await docm(SYNTHETIC_PROJECT, { label: 'Tools', body: 'edited' }),
		] as const;
		const { overlap } = await mergeMacros(files);
		expect(overlap).toMatchObject({ where: 'Ribbon', theirs: { text: 'Tools' } });
		const gone = await withMacrosOf(files[2], files[1]);
		expect((await read(gone)).ribbon).toBeUndefined();
		expect(await macroMergeIssue(...files, gone, undefined, files[1])).toBeUndefined();
		const back = await withMacrosOf(gone, files[2]);
		expect((await read(back)).ribbon).toContain('Tools');
	});

	it('does not make a file runnable, or mix file formats and signed packages', async () => {
		const base = await docm(undefined);
		const plain = await JSZip.loadAsync(await docm(undefined));
		const types = await plain.file('[Content_Types].xml')!.async('string');
		plain.file(
			'[Content_Types].xml',
			types.replace(
				DOCM,
				'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
			),
		);
		const docx = await plain.generateAsync({ type: 'uint8array' });
		expect((await mergeMacros([base, docx, await docm(SYNTHETIC_PROJECT)])).issue).toContain(
			'format changed',
		);
		// A project put into a file that is not macro-enabled is refused, not declared runnable.
		const merged = await withMacrosOf(docx, await docm(SYNTHETIC_PROJECT));
		expect(await macroMergeIssue(docx, docx, docx, merged, undefined, docx)).toBeDefined();
	});

	it('keeps the refusal of an old signature on new code', async () => {
		const files = [
			await docm(SYNTHETIC_PROJECT, { signatures: ['agile'] }),
			await docm(OTHER_PROJECT, { signatures: ['agile'] }),
			await docm(Uint8Array.of(...SYNTHETIC_PROJECT, 4)),
		] as const;
		const merged = await withMacrosOf(files[2], files[1]);
		expect(await macroMergeIssue(...files, merged, undefined, files[1])).toContain('signature');
	});
});
