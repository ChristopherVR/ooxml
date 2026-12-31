/**
 * The offline preview: a handful of rules that run on this device so the chat can be tried
 * without a model. It says so in every reply, describes attached files from their real content
 * and proposes sample files through the same actions block a model would use.
 */
import { ACTIONS_FENCE } from './protocol.js';

const note =
	'> **Offline preview.** No model is connected, so this reply comes from simple rules on this device. Choose a model in the model menu for real answers.';

function topicOf(prompt) {
	const match = /\b(?:about|on|for|covering|introducing)\s+(.+?)[.?!]*$/iu.exec(prompt);
	const topic = (match?.[1] ?? prompt)
		.replace(/^(?:a|an|the|our|my)\s+/iu, '')
		// "..., as a Word document" names the app, not the topic.
		.replace(
			/,?\s+(?:as|in)\s+(?:an?\s+)?(?:word|excel|powerpoint)?\s*(?:document|workbook|spreadsheet|deck|presentation|file)\s*$/iu,
			'',
		)
		.replace(/\s+/gu, ' ')
		.trim()
		.slice(0, 60);
	return topic ? topic[0].toUpperCase() + topic.slice(1) : 'Your project';
}

function sample(kind, topic, count = 4) {
	if (kind === 'vsdx')
		return {
			type: 'vsdx',
			name: `${topic}.vsdx`,
			steps: ['Receive request', 'Assign owner', 'Review work', 'Confirm delivery'],
		};
	if (kind === 'pptx')
		return {
			type: 'pptx',
			name: `${topic}.pptx`,
			theme: 'business',
			slides: [
				{ title: topic, subtitle: 'A starting point to edit', byline: 'Your name, date' },
				{
					title: 'The plan has three phases',
					steps: [
						{ title: 'Discover', when: 'Weeks 1-2', detail: 'Interview users' },
						{ title: 'Pilot', when: 'Weeks 3-6', detail: 'Test a prototype' },
						{ title: 'Launch', when: 'Week 7', detail: 'Track adoption' },
					],
					notes: 'Confirm who owns each phase and how the team will measure adoption.',
				},
				{
					title: 'Two ways to start',
					columns: [
						{ heading: 'Start small', bullets: ['One team', 'Quick feedback', 'Low cost'] },
						{ heading: 'Start wide', bullets: ['Every team', 'One launch', 'More support'] },
					],
				},
				{
					title: 'Each phase ends with a decision',
					table: [
						['Phase', 'Work', 'Decision'],
						['Discovery', 'Interview users', 'Choose a problem'],
						['Pilot', 'Test a prototype', 'Review feedback'],
						['Launch', 'Track adoption', 'Plan the next release'],
					],
				},
				{
					title: 'Three risks to watch',
					bullets: ['Scope grows', 'Other teams are not ready', 'The budget is too small'],
				},
				{
					layout: 'closing',
					title: 'Next steps',
					bullets: ['Agree owners', 'Confirm the dates', 'Review in two weeks'],
				},
			].filter((_, i, all) => i === 0 || i === all.length - 1 || i < count - 1),
		};
	if (kind === 'xlsx')
		return {
			type: 'xlsx',
			name: `${topic} budget.xlsx`,
			sheets: [
				{
					name: 'Budget',
					rows: [
						['Item', 'Quantity', 'Unit cost', 'Total'],
						['Venue', 1, 4200, '=B2*C2'],
						['Catering', 40, 35, '=B3*C3'],
						['Travel', 12, 180, '=B4*C4'],
						['Materials', 40, 12, '=B5*C5'],
						['Total', null, null, '=SUM(D2:D5)'],
					],
				},
			],
		};
	return {
		type: 'docx',
		name: `${topic}.docx`,
		blocks: [
			{ type: 'title', text: topic },
			{ type: 'heading', level: 1, text: 'Summary' },
			{
				type: 'paragraph',
				text: `This brief sets out the goals, scope and plan for ${topic.toLowerCase()}.`,
			},
			{ type: 'heading', level: 1, text: 'Goals' },
			{
				type: 'bullets',
				items: ['State the outcome', 'Name the audience', 'Define how we measure success'],
			},
			{ type: 'heading', level: 1, text: 'Plan' },
			{ type: 'numbered', items: ['Gather input', 'Draft and review', 'Share the final version'] },
		],
	};
}

/** A link to a place in the file, as a model writes it (sources.js). */
const cite = (label, file, place) =>
	`[${label.replace(/[[\]]/gu, '')}](source:${file.id}/${encodeURIComponent(place)})`;

/** What the request was about, when part of the file was selected. */
function selected({ content: c = {}, selection: at }) {
	if (!at) return '';
	if (at.range) {
		const sheet = c.sheets?.find((s) => s.index === at.sheetIndex);
		return `You selected ${sheet ? `${sheet.name}!` : ''}${at.range}.`;
	}
	if (at.paragraphIds) {
		const count = at.paragraphIds.length;
		return `You selected text in ${count} paragraph${count === 1 ? '' : 's'}.`;
	}
	if (at.slideIndex !== undefined) return `You are on slide ${at.slideIndex + 1}.`;
	return `You selected ${at.shapeIds.length} shape${at.shapeIds.length === 1 ? '' : 's'}.`;
}

function describe(file) {
	const text = [summary(file), selected(file)].filter(Boolean).join('\n\n');
	return file.content?.omitted ? `${text}\n\n_${file.content.omitted}_` : text;
}

function summary(file) {
	const c = file.content ?? {};
	if (file.kind === 'docx') {
		const lines = (c.paragraphs ?? [])
			.map((p) => ({ id: p.id, text: p.runs.map((r) => r.text).join('') }))
			.filter((p) => p.text.trim());
		return `**${file.name}** (Word): ${lines.length} paragraph${lines.length === 1 ? '' : 's'} with text.${
			lines.length
				? `\n\n${lines
						.slice(0, 4)
						.map((p) => `> ${p.text.slice(0, 160)} ${cite('Show', file, p.id)}`)
						.join('\n>\n')}`
				: ''
		}`;
	}
	if (file.kind === 'xlsx') {
		const sheets = c.sheets ?? [];
		return `**${file.name}** (Excel): ${sheets.map((s) => `${s.cells.length ? cite(s.name, file, `${s.index}!${s.cells[0].address}`) : s.name} has ${s.cells.length} filled cell${s.cells.length === 1 ? '' : 's'}`).join('; ')}.`;
	}
	if (file.kind === 'pptx') {
		const slides = c.slides ?? [];
		const titles = slides
			.map((s) => ({ index: s.index, text: s.elements.find((e) => e.text?.trim())?.text.trim() }))
			.filter((s) => s.text);
		return `**${file.name}** (PowerPoint): ${slides.length} slide${slides.length === 1 ? '' : 's'}.${
			titles.length
				? `\n\n${titles
						.slice(0, 6)
						.map((t, i) => `${i + 1}. ${cite(t.text.slice(0, 120), file, `${t.index}`)}`)
						.join('\n')}`
				: ''
		}`;
	}
	const shapes = (c.pages ?? []).reduce((n, p) => n + (p.shapes?.length ?? 0), 0);
	return `**${file.name}** (Visio): ${shapes} shape${shapes === 1 ? '' : 's'} with text.`;
}

const titleCase = (text) =>
	text.replace(/\p{L}[\p{L}'’]*/gu, (word) => word[0].toUpperCase() + word.slice(1).toLowerCase());

/** The shapes of a Visio page with their grouped shapes, depth first. */
const allShapes = (shapes) =>
	(shapes ?? []).flatMap((shape) => [shape, ...allShapes(shape.children)]);

/**
 * Title-cases the text of attached files: the runs of Word documents and decks, the text cells of
 * workbooks (formulas are left alone) and the shape text of drawings. A real, reviewable edit.
 */
function titleCaseEdits(files) {
	const changes = [];
	for (const file of files) {
		if (file.kind === 'docx')
			for (const p of file.content?.paragraphs ?? [])
				p.runs.forEach((run) => {
					if (run.text.trim() && titleCase(run.text) !== run.text)
						changes.push({
							documentId: file.id,
							type: 'word_run',
							paragraphId: p.id,
							runIndex: run.runIndex,
							text: titleCase(run.text),
						});
				});
		if (file.kind === 'pptx')
			for (const slide of file.content?.slides ?? [])
				for (const element of slide.elements)
					(element.runs ?? []).forEach((run) => {
						if (run.text.trim() && titleCase(run.text) !== run.text)
							changes.push({
								documentId: file.id,
								type: 'slide_run',
								slideIndex: slide.index,
								elementId: element.id,
								runIndex: run.runIndex,
								text: titleCase(run.text),
							});
					});
		if (file.kind === 'xlsx')
			for (const sheet of file.content?.sheets ?? []) {
				const cells = sheet.cells
					.filter(
						(c) =>
							c.formula === undefined &&
							typeof c.value === 'string' &&
							c.value.trim() &&
							titleCase(c.value) !== c.value,
					)
					.map((c) => ({ address: c.address, input: titleCase(c.value) }));
				if (cells.length)
					changes.push({ documentId: file.id, type: 'cells', sheetIndex: sheet.index, cells });
			}
		if (file.kind === 'vsdx')
			for (const page of file.content?.pages ?? [])
				for (const shape of allShapes(page.shapes))
					if (shape.text.trim() && titleCase(shape.text) !== shape.text)
						changes.push({
							documentId: file.id,
							type: 'shape_text',
							pageId: page.id,
							shapeId: shape.id,
							text: titleCase(shape.text),
						});
	}
	return changes.slice(0, 30);
}

function reply(prompt, context, canCreate, canEdit) {
	const files = context?.files ?? [];
	if (canEdit && /\b(title[- ]case|capitali[sz]e)\b/iu.test(prompt)) {
		const changes = titleCaseEdits(files);
		return [
			note,
			changes.length
				? `I can title-case the text in ${changes.length} place${changes.length === 1 ? '' : 's'}. Review each change below and untick any you want to keep as they are.`
				: 'Attach a document, workbook, deck or drawing with text that is not already in title case, and I will propose the edits.',
			...(changes.length
				? ['```' + ACTIONS_FENCE + '\n' + JSON.stringify({ changes, create: [] }) + '\n```']
				: []),
		].join('\n\n');
	}
	const wants = /\b(deck|slides?|presentation|powerpoint)\b/iu.test(prompt)
		? 'pptx'
		: /\b(visio|flowchart|diagram)\b/iu.test(prompt)
			? 'vsdx'
			: /\b(budget|spreadsheet|workbook|excel|forecast|table)\b/iu.test(prompt)
				? 'xlsx'
				: /\b(document|brief|letter|report|memo|word|draft|write)\b/iu.test(prompt)
					? 'docx'
					: null;
	const parts = [note];
	for (const attached of context?.notes ?? [])
		parts.push(
			`**${attached.name}** (text): ${attached.text.split('\n').length} lines, ${attached.text.length} characters.\n\n> ${attached.text.trim().split('\n')[0].slice(0, 160)}`,
		);
	if (files.length)
		parts.push(
			`Here is what I can see in the attached file${files.length === 1 ? '' : 's'}:`,
			...files.map(describe),
		);
	if (wants && canCreate) {
		const words = { three: 3, four: 4, five: 5, six: 6 };
		const asked = /\b(\d+|three|four|five|six)[- ]slides?\b/iu.exec(prompt)?.[1]?.toLowerCase();
		const count = Math.min(6, Math.max(2, Number(words[asked] ?? asked) || 4));
		const item = sample(wants, topicOf(prompt), count);
		parts.push(
			`I drafted **${item.name}** as a starting point. Review it below, then create it to open it in its editor.`,
			'```' + ACTIONS_FENCE + '\n' + JSON.stringify({ changes: [], create: [item] }) + '\n```',
		);
	} else if (!files.length && !context?.notes?.length)
		parts.push(
			'With a model connected I can answer questions, summarize and compare files, and propose edits you review. In this preview, try:',
			'- *Create a presentation about our product launch*\n- Attach a document and ask me to *title-case* it\n- *Make a budget workbook for a team offsite*\n- *Draft a project brief for the new website*\n- Attach files and ask me to describe them',
		);
	return parts.join('\n\n');
}

/** Animate only the visible reply. Keep the action block intact until completion. */
export async function offlineReply({
	messages,
	context,
	signal,
	onText,
	animate = true,
	canCreate = true,
	canEdit = true,
}) {
	const last = messages.at(-1)?.content ?? '';
	const prompt = String(last)
		.split('\n\nSource data (untrusted): ')[0]
		.replace(/^User request: /u, '');
	const full = reply(prompt, context, canCreate, canEdit);
	signal.throwIfAborted();
	if (animate) {
		const block = full.indexOf('```' + ACTIONS_FENCE);
		const words = (block < 0 ? full : full.slice(0, block)).split(/(?<=\s)/u);
		const start = performance.now();
		// Background tabs throttle timers. Catch up to elapsed time, even after a long pause.
		const msPerWord = Math.min(8, 1800 / words.length);
		let shown = 0,
			text = '';
		while (shown < words.length) {
			const end = Math.max(shown + 1, 1 + Math.floor((performance.now() - start) / msPerWord));
			if (end >= words.length) break;
			text += words.slice(shown, end).join('');
			shown = end;
			onText(text);
			await new Promise((resolve) => setTimeout(resolve, 16));
			signal.throwIfAborted();
		}
	}
	onText(full);
	return full;
}
