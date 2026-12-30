import { PptxHandler } from 'ooxml-core/pptx';

const navy = '#102D49';
const mint = '#8DEBCD';
const cream = '#FFF4E5';
const plum = '#3D203D';
const orange = '#F26437';
const white = '#FFFFFF';

function text(
	slide,
	label,
	x,
	y,
	width,
	height,
	fontSize,
	color,
	bold = false,
	verticalAlignment = 'middle',
) {
	slide.addText(label, {
		x,
		y,
		width,
		height,
		fontSize,
		color,
		bold,
		fontFamily: 'Calibri',
		insets: { left: 0, right: 0, top: 0, bottom: 0 },
		verticalAlignment,
		autoFit: 'shrinkText',
	});
}

function shape(slide, type, x, y, width, height, color, path) {
	slide.addShape(type, {
		x,
		y,
		width,
		height,
		fill: { type: 'solid', color },
		stroke: { color: 'transparent' },
		...(path && { paths: [{ d: path, width, height, stroke: false }] }),
	});
}

function updateCover(slide) {
	text(slide, 'Community programme', 86, 64, 600, 40, 25, mint, true);
	text(slide, 'Project update', 80, 244, 700, 125, 89, white, true);
	text(slide, 'Repair workshop', 86, 366, 600, 70, 42, mint);
	text(slide, '14 March    /    Maya Chen', 86, 595, 550, 44, 25, white);
	['#275A90', '#357CC6', '#72BAFF', mint].forEach((color, i) => {
		const height = 130 + i * 105;
		shape(slide, 'rect', 775 + i * 116, 628 - height, 93, height, color);
	});
	slide.setNotes('Name the project, the reporting date and the person who can answer questions.');
}

function pitchCover(slide) {
	text(slide, 'Pilot proposal', 86, 64, 600, 40, 25, plum, true);
	text(slide, 'Daybreak', 80, 238, 675, 125, 110, plum, true);
	text(slide, 'A neighbourhood tool library', 86, 373, 630, 61, 38, plum);
	text(slide, 'Maya Chen    /    Community partnerships', 86, 595, 600, 48, 25, plum);
	shape(slide, 'ellipse', 802, 120, 390, 390, orange);
	shape(slide, 'rect', 680, 316, 600, 404, '#BB6261', 'M0 404 Q200 42 600 0 L600 404 Z');
	shape(slide, 'rect', 680, 404, 600, 316, plum, 'M0 316 Q215 34 600 0 L600 316 Z');
	slide.setNotes(
		'Introduce the idea in one line. Explain who will use it and where the pilot will happen.',
	);
}

const update = {
	background: navy,
	foreground: white,
	accent: mint,
	chart: '#2866A4',
	cover: updateCover,
	summary: 'Ready to open bookings',
	points: [
		['6', 'volunteers', 'All six repairers have confirmed their shifts.'],
		['2', 'workstations', 'One table for clothing and one for bicycles.'],
		['20', 'places', 'Ten advance bookings and ten walk-ins.'],
	],
	summaryNotes:
		'Explain what has changed since the last review. Call out the numbers that affect capacity.',
	budget: 'Workshop supplies',
	figure: '£270',
	caption: 'committed from a £350 budget',
	detail: 'The remaining £80 covers extra parts on the day.',
	categories: ['Spare parts', 'Gloves', 'Signs'],
	values: [135, 75, 60],
	budgetNotes: 'Edit the chart data and update the headline total when the figures change.',
	next: 'Before opening day',
	steps: [
		['17 March', 'Alex opens bookings and publishes the tool list.'],
		['24 March', 'Sam runs a safety briefing with the volunteers.'],
		['29 March', 'Maya welcomes visitors and records each repair.'],
	],
	nextNotes: 'Confirm each owner and date. Ask the team to flag any risk to opening day.',
};

const pitch = {
	background: cream,
	foreground: plum,
	accent: '#9E361B',
	chart: orange,
	cover: pitchCover,
	summary: 'One drill can serve a whole street',
	points: [
		['Buy', 'The problem', 'A neighbour needs a drill for a single shelf. A new one costs £60.'],
		['Borrow', 'Our idea', 'Reserve a tool online and collect it from the local library.'],
		['Return', 'The benefit', 'A volunteer checks it and puts it back in circulation.'],
	],
	summaryNotes:
		'Start with one person and a specific need. Show the audience how the service works.',
	budget: 'A 12-week pilot',
	figure: '£1,200',
	caption: 'to start a library of 30 tools',
	detail: 'The pilot will track loans, repeat visits and the cost of repairs.',
	categories: ['Tools', 'Storage', 'Repairs'],
	values: [800, 250, 150],
	budgetNotes:
		'These are example costs in pounds. Use Edit Data on the chart to replace them and update the total.',
	next: 'The proposal',
	steps: [
		['Funding', 'Approve £1,200 for tools, storage and repairs.'],
		['Space', 'Offer a lockable cabinet and a weekly collection slot.'],
		['Review', 'Meet in week 12 to decide whether to expand.'],
	],
	nextNotes:
		'Ask for a specific commitment. Agree on who will confirm it and when to review the results.',
};

function summary(slide, item) {
	text(slide, item.summary, 80, 60, 1120, 100, 60, item.foreground, true);
	item.points.forEach(([value, label, detail], i) => {
		const x = 84 + 382 * i;
		shape(slide, 'rect', x, 228, 338, 5, item.accent);
		text(slide, value, x, 247, 338, 125, 78, item.accent, true);
		text(slide, label, x, 380, 338, 58, 34, item.foreground, true);
		text(slide, detail, x, 470, 338, 156, 28, item.foreground, false, 'top');
	});
	slide.setNotes(item.summaryNotes);
}

function budget(slide, item) {
	text(slide, item.budget, 80, 60, 1120, 100, 60, item.foreground, true);
	text(slide, item.figure, 80, 210, 468, 130, 96, item.accent, true);
	text(slide, item.caption, 84, 335, 435, 108, 35, item.foreground, true);
	text(slide, item.detail, 84, 470, 430, 144, 28, item.foreground);
	slide.addChart(
		'bar',
		{
			categories: item.categories,
			series: [{ name: 'Cost (£)', values: item.values, color: item.chart }],
			hasLegend: false,
			gapWidth: 65,
			embedWorkbook: true,
			axes: {
				catAx: { font: { size: 15, bold: true, color: navy } },
				valAx: { font: { size: 13, color: navy }, min: 0, numberFormat: '"£"0' },
			},
			chartArea: { fill: white },
		},
		{ x: 565, y: 192, width: 630, height: 427 },
	);
	slide.setNotes(item.budgetNotes);
}

function nextSteps(slide, item) {
	text(slide, item.next, 80, 60, 1120, 100, 60, item.foreground, true);
	item.steps.forEach(([label, detail], i) => {
		const y = 213 + 138 * i;
		shape(slide, 'rect', 84, y, 1112, 2, item.accent);
		text(slide, label, 84, y + 8, 268, 117, 35, item.accent, true);
		text(slide, detail, 360, y + 8, 828, 117, 31, item.foreground);
	});
	slide.setNotes(item.nextNotes);
}

export async function makePresentation({ id, title }) {
	const item = id === 'project-update' ? update : pitch;
	const { handler, data, createSlide } = await PptxHandler.createBlank({
		title,
		theme: { name: title, colors: { accent1: item.chart, accent2: item.foreground } },
	});
	try {
		for (const draw of [item.cover, summary, budget, nextSteps]) {
			const slide = createSlide('Blank').setBackground({ type: 'solid', color: item.background });
			draw(slide, item);
			data.slides.push(slide.build());
		}
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}
