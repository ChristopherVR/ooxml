import { createDocument, saveDocx } from 'ooxml-core/docx';

const brief = {
	accent: '#1C55A5',
	tint: '#E8F1FC',
	details: 'Repair workshop   /   Maya Chen, project lead   /   3 March',
	sections: [
		[
			'Goal',
			'Help 20 neighbours fix a broken household item at the library on 29 March. Aim for at least 15 repairs and ask each visitor what they learned.',
		],
		[
			'Scope',
			'Run two staffed tables for clothing and bicycles. Keep ten places for walk-ins. Refer electrical repairs to a qualified local service.',
		],
	],
	table: 'Milestones',
	rows: [
		['Deliverable', 'Owner', 'Due'],
		['Confirm venue and tool list', 'Maya Chen', '7 March'],
		['Recruit six volunteer repairers', 'Sam Ellis', '14 March'],
		['Publish the booking form', 'Alex Patel', '17 March'],
		['Run the workshop', 'All leads', '29 March'],
	],
	close: [
		'Decision needed',
		'Approve up to £350 for supplies by 7 March. If fewer than four volunteers sign up, run one repair table and reduce capacity to ten visitors.',
	],
};

const notes = {
	accent: '#00695F',
	tint: '#E4F4EF',
	details: 'Repair workshop   /   7 March, 10:00   /   Library meeting room',
	sections: [
		['Participants', 'Maya Chen (chair), Sam Ellis (volunteers) and Alex Patel (bookings).'],
		[
			'Agenda',
			'Confirm the budget and room layout. Agree on the number of bookings and the deadline for recruiting volunteers.',
		],
		[
			'Decisions',
			'The group approved £350 for supplies. Use the main hall for clothing and bicycle repairs. Reserve half of the 20 places for walk-ins.',
		],
	],
	table: 'Action items',
	rows: [
		['Action', 'Owner', 'Due'],
		['Send the room plan to the library', 'Maya Chen', '10 March'],
		['Confirm six volunteer repairers', 'Sam Ellis', '14 March'],
		['Open ten advance bookings', 'Alex Patel', '17 March'],
	],
	close: [
		'Next meeting',
		'14 March at 10:00 in the library. Review volunteer numbers before opening bookings.',
	],
};

const ink = '#122F4E';
const body = '#23394B';

export function makeDocument({ id, title }) {
	const content = id === 'project-brief' ? brief : notes;
	const { accent, tint } = content;
	const document = createDocument();
	let sequence = 0;
	const paragraph = (text, run = {}, format = {}) => ({
		type: 'paragraph',
		id: `p${++sequence}`,
		runs: [{ text, fontSize: 11.5, color: body, ...run }],
		spacingAfterTwips: 80,
		lineSpacingRule: 'auto',
		lineSpacingTwips: 282,
		...format,
	});
	const heading = (text) =>
		paragraph(
			text,
			{ bold: true, color: accent, fontSize: 15 },
			{
				style: 'Heading1',
				keepNext: true,
				spacingBeforeTwips: 235,
				spacingAfterTwips: 45,
			},
		);
	const section = ([label, text]) => [heading(label), paragraph(text)];

	// Word's default letter page has 6.5 inches between margins (9,360 twips).
	const grid = [5160, 2380, 1820];
	const table = {
		type: 'table',
		id: 't1',
		layout: 'fixed',
		grid,
		widthTwips: 9360,
		cellMargins: { left: 140, right: 140, top: 92, bottom: 92 },
		rowProperties: content.rows.map((_, i) => ({ header: i === 0, cantSplit: true })),
		rows: content.rows.map((row, i) =>
			row.map((text, column) => ({
				widthTwips: grid[column],
				shadingFill: i === 0 ? accent : i % 2 ? tint : '#F6F8FB',
				paragraphs: [
					paragraph(
						text,
						{ bold: i === 0, color: i === 0 ? '#FFFFFF' : ink, fontSize: 11 },
						{ spacingAfterTwips: 0, lineSpacingTwips: 240 },
					),
				],
			})),
		),
	};
	document.blocks = [
		paragraph(
			'',
			{ fontSize: 4 },
			{
				shadingFill: accent,
				lineSpacingRule: 'exact',
				lineSpacingTwips: 90,
				spacingAfterTwips: 225,
				keepNext: true,
			},
		),
		paragraph(
			title,
			{ fontSize: 31, bold: true, color: ink },
			{
				style: 'Title',
				keepNext: true,
				lineSpacingTwips: 240,
			},
		),
		paragraph(content.details, { fontSize: 11, bold: true, color: accent }),
		...content.sections.flatMap(section),
		heading(content.table),
		table,
		...section(content.close),
	];
	return saveDocx(document);
}
