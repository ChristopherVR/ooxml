import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

const body = cell('PinX', 2) + cell('PinY', 2) + cell('Width', 3) + cell('Height', 1) + rectangle;
const withSheet = (formula: string, unit = '') =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', body + '<Text>Orig</Text>')}</Shapes>`,
				pageCells: section(
					'User',
					`<Row N="W"><Cell N="Value" V="3" ${unit} F="${formula}"/></Row>`,
				),
			},
		],
	});
const part = async (bytes: Uint8Array, name: string) =>
	(await (await JSZip.loadAsync(bytes)).file(name)!.async('string')) as string;
const edits = [
	{ type: 'format-shape', pageId: '0', shapeId: '1', lineWeight: 2 },
	{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: 'Changed' },
] as const;

describe('a page sheet formula no edit reaches', () => {
	for (const formula of ['1+1', 'Sheet.1!Width', 'ThePage!PageWidth'])
		for (const command of edits)
			it(`does not refuse ${command.type} (${formula})`, async () => {
				const source = await withSheet(formula, 'U="DL"');
				const saved = await editVsdx(source, [command]);
				expect(saved.changedParts).not.toContain('visio/pages/pages.xml');
				expect(await part(saved.bytes, 'visio/pages/pages.xml')).toBe(
					await part(source, 'visio/pages/pages.xml'),
				);
			});
	it('still refuses a text edit that a sheet formula reads', async () => {
		const source = await withSheet('LEN(SHAPETEXT(Sheet.1!TheText))');
		await expect(editVsdx(source, [edits[1]])).rejects.toMatchObject({
			code: 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
		});
	});
});
