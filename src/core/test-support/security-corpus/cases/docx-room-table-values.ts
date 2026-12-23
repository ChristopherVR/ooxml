import JSZip from 'jszip';
import { layoutDocumentModel } from '../../../docx/layout/layout';
import { createDocument } from '../../../docx/model';
import { saveDocx } from '../../../docx/save';
import { checkedBlocks } from '../../../docx/ui/story-data';
import type { SecurityCase } from '../case';

const paragraph = (id: string) => `{"type":"paragraph","id":"${id}","runs":[{"text":"${id}"}]}`;
const cell = (id: string, more = '') => `{"paragraphs":[${paragraph(id)}]${more}}`;

/** What a room's JSON can hold where a table, a row or a cell has a width; 1e999 reads as infinity. */
const widths = ['"x"', '-1', '1e-300', '1e300', '1e999', '{}', 'true'];
const inputs = ['autofit', 'fixed'].flatMap((layout) => widths.map((width) => [layout, width]));

// Such a width was written as `w:w="NaN"`, which Word refuses to open, and layout turned every
// column of the table into no number or threw. A colour or an attribute name of the wrong kind
// made each save throw.
export const cases: readonly SecurityCase[] = [
	{
		name: 'table widths from a shared Word document are saved and laid out as numbers only',
		limits: { ms: 5_000, heapMb: 256 },
		run: () =>
			Promise.all(
				inputs.map(async ([layoutType, width]) => {
					const row = `{"header":true,"gridBefore":1,"widthBeforeTwips":${width},"widthBeforePercent":${width}}`;
					const bad =
						`,"widthPercent":${width},"percentageShading":{"pattern":"pct20","color":5}` +
						`,"writtenProperties":{"tcFitText":{"a b":"1"}}`;
					const table =
						`{"type":"table","id":"t","layout":"${layoutType}","widthPercent":${width},"grid":[2000,2000]` +
						`,"rowProperties":[${row},{}],"rows":[[${cell('a', bad)}],[${cell('b')},${cell('c')}]]}`;
					const model = createDocument();
					model.blocks = checkedBlocks(JSON.parse(`[${table},${paragraph('end')}]`));
					const zip = await JSZip.loadAsync(await saveDocx(model));
					const xml = await zip.file('word/document.xml')!.async('string');
					const layout = layoutDocumentModel(model, {
						widthOf: (text: string) => text.length * 6,
						lineHeightOf: () => 14,
					});
					const sizes = layout.pages[0]!.columns[0]!.blocks.flatMap((block) =>
						block.kind === 'table'
							? block.rows.flatMap((line) =>
									(line.geometry ?? []).flatMap(({ xPx, widthPx }) => [xPx, widthPx]),
								)
							: [],
					);
					return [
						xml.includes('<w:tblHeader'),
						/ w:w="(?!\d+")/.test(xml),
						sizes.length === 6 && sizes.every(Number.isFinite),
					].join();
				}),
			),
		expected: inputs.map(() => 'true,false,true'),
	},
];
