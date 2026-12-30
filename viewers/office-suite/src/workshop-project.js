import { createStarter } from './starters.js';

// Each example is built on this device with the corresponding editor's file writer.
// The selection dialog needs only labels. Leave all engines idle until confirmation.
export const workshopFiles = [
	{
		name: 'Project brief.docx',
		kind: 'docx',
		description: 'Goal and milestones',
		make: () => createStarter('project-brief'),
	},
	{
		name: 'Meeting notes.docx',
		kind: 'docx',
		description: 'Decisions and owners',
		make: () => createStarter('meeting-notes'),
	},
	{
		name: 'Workshop budget.xlsx',
		kind: 'xlsx',
		description: 'Expenses and live totals',
		make: budget,
	},
	{
		name: 'Project update.pptx',
		kind: 'pptx',
		description: 'Four slides with a chart',
		make: () => createStarter('project-update'),
	},
	{
		name: 'Workshop flow.vsdx',
		kind: 'vsdx',
		description: 'Visitor and volunteer handoffs',
		make: flow,
	},
];

async function budget() {
	const { makeWorkbook } = await import('./starters-workbook.js');
	return makeWorkbook({ id: 'budget' }, (book, style) => {
		book.setCellInput(0, 0, 0, 'Repair workshop supplies');
		const entries = [
			['Category', 'Budget', 'Committed', 'Available'],
			['Spare parts', 150, 135],
			['Gloves', 80, 75],
			['Signs', 60, 60],
			['Extra bicycle parts', 35, 0],
			['Sewing supplies', 20, 0],
			['Reserve', 5, 0],
		];
		for (const [i, row] of entries.entries()) {
			row.forEach((v, column) => book.setCellInput(0, i + 2, column, String(v)));
			if (i) book.setCellInput(0, i + 2, 3, `=B${i + 3}-C${i + 3}`);
		}
		book.setColumnWidth(0, [0], 29);
		style(['B4:D10'], { numFmt: '"£"#,##0.00;[Red]("£"#,##0.00);"-"' });
	});
}

async function flow() {
	const bytes = await createStarter('cross-functional-flowchart');
	const { parseVsdx, editVsdx } = await import('ooxml-core/visio');
	const [page] = (await parseVsdx(bytes)).pages;
	const labels = {
		50: 'Repair workshop',
		10: 'Visitor',
		11: 'Welcome team',
		12: 'Repair team',
		1: 'Bring item',
		2: 'Check in',
		3: 'Can we fix it?',
		4: 'Repair together',
	};
	const edits = Object.entries(labels).map(([shapeId, text]) => ({
		type: 'replace-plain-text',
		pageId: page.id,
		shapeId,
		text,
	}));
	const labelled = await editVsdx(bytes, edits);
	const drawing = await editVsdx(labelled.bytes, [
		{ type: 'rename-page', pageId: page.id, name: 'Workshop flow' },
	]);
	return drawing.bytes;
}
