import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createStarter, starters } from './starters.js';

test('Home offers unique starter IDs and refuses unknown choices', async () => {
	assert.equal(new Set(starters.map(({ id }) => id)).size, starters.length);
	assert.deepEqual(
		new Set(starters.map(({ kind }) => kind)),
		new Set(['docx', 'xlsx', 'pptx', 'vsdx']),
	);
	await assert.rejects(createStarter('missing'), /Unknown starter/);
});

for (const { id, kind, title } of starters) {
	if (kind === 'docx')
		test(`${title} keeps a working table and headings after a Word edit`, async () => {
			const { loadDocx } = await import('ooxml-core/docx');
			const document = await loadDocx(await createStarter(id));
			const model = structuredClone(document.model);
			const table = model.blocks.find((block) => block.type === 'table');
			assert.ok(table.structureEditable);
			table.rows[1][0].paragraphs[0].runs[0].text = 'Book the venue';
			const { model: saved } = await loadDocx(await document.save(model));
			assert.equal(saved.blocks.find((block) => block.style === 'Title').runs[0].text, title);
			assert.ok(saved.blocks.some((block) => block.style === 'Heading1'));
			const result = saved.blocks.find((block) => block.type === 'table');
			assert.equal(result.rows[1][0].paragraphs[0].runs[0].text, 'Book the venue');
			assert.ok(result.rowProperties[0].header);
			assert.equal(result.rows[0][0].shadingFill, table.rows[0][0].shadingFill);
		});

	if (kind === 'xlsx')
		test(`${title} recalculates an edited input and retains its formula`, async () => {
			const { createEditSession, loadXlsx, saveXlsx } = await import('ooxml-core/xlsx');
			const session = createEditSession(await loadXlsx(await createStarter(id)));
			const budget = id === 'budget';
			// B4 is planned income, B8 is the number of consulting hours.
			session.setCellInput(0, budget ? 3 : 7, 1, budget ? '4400' : '10');
			const saved = await loadXlsx(await saveXlsx(session.workbook));
			const rows = saved.sheets[0].rows;
			const total = budget ? rows.get(9).get(1) : rows.get(14).get(3);
			assert.ok(total.formula);
			assert.equal(total.value, budget ? 1650 : 2156.25);
		});

	if (kind === 'pptx')
		test(`${title} saves chart edits into its embedded workbook`, async () => {
			const { PptxHandler } = await import('ooxml-core/pptx');
			const { loadXlsx } = await import('ooxml-core/xlsx');
			const source = new PptxHandler();
			const saved = new PptxHandler();
			const chartOf = (deck) =>
				deck.slides.flatMap((slide) => slide.elements).find((el) => el.type === 'chart').chartData;
			try {
				const deck = await source.load((await createStarter(id)).slice().buffer);
				assert.equal(deck.slides.length, 4);
				assert.ok(
					deck.slides.every(
						(slide) => slide.notes && slide.elements.some((el) => el.type === 'text'),
					),
				);
				chartOf(deck).series[0].values[0] = 175;
				const result = chartOf(await saved.load((await source.save(deck.slides)).slice().buffer));
				assert.equal(result.series[0].values[0], 175);
				const workbook = await loadXlsx(result.externalData.embeddedWorkbookData);
				assert.equal(workbook.sheets[0].rows.get(1).get(1).value, 175);
			} finally {
				source.dispose();
				saved.dispose();
			}
		});

	if (kind === 'vsdx')
		test(`${title} retains its connectors when renamed`, async () => {
			const { parseVsdx, editVsdx } = await import('ooxml-core/visio');
			const bytes = await createStarter(id);
			const [page] = (await parseVsdx(bytes)).pages;
			assert.equal(page.connectors.length, id === 'organization-chart' ? 10 : 6);
			const result = await editVsdx(bytes, [
				{ type: 'rename-page', pageId: page.id, name: 'Plan' },
			]);
			const [saved] = (await parseVsdx(result.bytes)).pages;
			assert.equal(saved.name, 'Plan');
			assert.deepEqual(saved.connectors, page.connectors);
		});
}
