import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { documentParagraphs } from '../cell-blocks';
import { loadDocx, mergeFields } from '../index';
import { code, complex, marker, paragraph, run, template } from './test-fixture';

const field = (instruction: string, cached?: string) => complex(code(instruction), cached);
const instructionBreak = (tail: string) =>
	`<w:r><w:br/><w:instrText xml:space="preserve">${tail}</w:instrText></w:r>`;
const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');

describe('mail merge saves Word field runs', () => {
	it.each([true, false])(
		'repeats table rows with noProof and removes region markers (unlink: %s)',
		async (unlink) => {
			const cell = (content: string) => `<w:tc>${paragraph(content)}</w:tc>`;
			const noProof = (text: string) => `<w:r><w:rPr><w:noProof/></w:rPr><w:t>${text}</w:t></w:r>`;
			const styledEnd = field(' MERGEFIELD TableEnd:Items ', '').replaceAll(
				'<w:r>',
				'<w:r><w:rPr><w:i/><w:w w:val="105"/></w:rPr>',
			);
			const loaded = await template(
				`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="1800"/></w:tblGrid><w:tr>${cell(
					field(' MERGEFIELD TableStart:Items ', '') +
						field(' MERGEFIELD Label ', 'placeholder').replace(
							run('placeholder'),
							noProof('«Label»'),
						),
				)}${cell(
					field(' MERGEFIELD Amount \\f " units" \\* MERGEFORMAT ', 'placeholder').replace(
						run('placeholder'),
						noProof('«Amount»'),
					) + styledEnd,
				)}</w:tr></w:tbl>`,
			);
			const { model } = await mergeFields(
				loaded.model,
				{
					values: {},
					regions: {
						Items: [
							{ Label: 'Label A', Amount: '10' },
							{ Label: 'Label B', Amount: '20' },
						],
					},
				},
				{ unlink },
			);
			const bytes = await loaded.save(model);
			const reopened = await loadDocx(bytes);
			const paragraphs = documentParagraphs(reopened.model.blocks);
			expect(paragraphs.map((p) => p.runs.map((item) => item.text).join(''))).toEqual([
				'Label A',
				'10 units',
				'Label B',
				'20 units',
			]);
			expect(paragraphs.map((p) => p.runs.find((item) => item.text)?.noProof)).toEqual([
				undefined,
				true,
				undefined,
				true,
			]);
			const xml = await documentXml(bytes);
			expect(xml).not.toMatch(/Table(?:Start|End):Items/);
			expect(xml).not.toContain('w:w w:val="105"');
		},
	);

	it.each([true, false])(
		'fills nested IF fields whose code contains a line break (unlink: %s)',
		async (unlink) => {
			const condition =
				marker('begin') +
				code(' MERGEFIELD Invoice ') +
				marker('separate') +
				code('«Invoice»') +
				marker('end');
			const delay = complex(
				code(' IF ') +
					field(' MERGEFIELD Delay ', '') +
					code(' = "0" "Due on receipt" "Due in ') +
					field(' MERGEFIELD Delay ', '') +
					code(' days" '),
				'',
			);
			const loaded = await template(
				paragraph(
					complex(
						code(' IF ') +
							condition +
							code(' &lt;&gt; "" "') +
							delay +
							code('" "Pro forma') +
							instructionBreak('" '),
						'',
					),
				),
			);
			for (const [Invoice, expected] of [
				['F-1', 'Due in 30 days'],
				['', 'Pro forma\n'],
			] as const) {
				const { model, results } = await mergeFields(
					loaded.model,
					{ values: { Invoice, Delay: '30' } },
					{ unlink },
				);
				expect(results).toContainEqual({ name: 'Invoice', story: 'body', status: 'filled' });
				const bytes = await loaded.save(model);
				const reopened = await loadDocx(bytes);
				expect(
					documentParagraphs(reopened.model.blocks).map((p) =>
						p.runs.map((item) => item.text).join(''),
					),
				).toEqual([expected]);
				const xml = await documentXml(bytes);
				if (unlink) expect(xml).not.toContain('MERGEFIELD');
				else {
					expect(xml).toContain('<w:br/><w:instrText xml:space="preserve">" ');
					expect(xml).not.toContain('«Invoice»');
					if (Invoice) {
						expect(xml).toContain('<w:instrText xml:space="preserve">F-1</w:instrText>');
						expect(xml).toContain('<w:instrText xml:space="preserve">30</w:instrText>');
					}
				}
			}
		},
	);

	it('replaces a saved IF result whose line break is in its own run', async () => {
		const reference = field(' MERGEFIELD ref ', '«ref»');
		const loaded = await template(
			paragraph(
				marker('begin') +
					code(' IF ') +
					reference +
					code(' &lt;&gt; "" "Lorem ipsum ') +
					reference +
					instructionBreak('dolor sit amet" "" ') +
					marker('separate') +
					run('Lorem ipsum «ref»') +
					'<w:r><w:br/></w:r>' +
					run('dolor sit amet') +
					marker('end'),
			),
		);
		for (const [ref, expected] of [
			['A-1', 'Lorem ipsum A-1\ndolor sit amet'],
			['', ''],
		] as const) {
			const { model } = await mergeFields(loaded.model, { values: { ref } });
			const bytes = await loaded.save(model);
			const reopened = await loadDocx(bytes);
			expect(
				documentParagraphs(reopened.model.blocks).map((p) =>
					p.runs.map((item) => item.text).join(''),
				),
			).toEqual([expected]);
			expect(await documentXml(bytes)).toContain(
				'<w:br/><w:instrText xml:space="preserve">dolor sit amet" "" ',
			);
		}
	});
});
