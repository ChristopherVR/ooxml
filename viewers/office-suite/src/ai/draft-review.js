/**
 * On-demand review of a proposed file, before it enters the workspace. Model text stays
 * text. Slides are images of the generated deck, never inline markup from the reply.
 */
const node = (tag, text, className) => {
	const el = document.createElement(tag);
	if (text !== undefined) el.textContent = text;
	if (className) el.className = className;
	return el;
};

function grid(rows, header = true) {
	const box = node('div', undefined, 'md-table');
	if (!rows.length) return node('p', 'Empty sheet');
	const table = box.appendChild(node('table'));
	let clipped = false;
	for (const [r, row] of rows.slice(0, 40).entries()) {
		const tr = table.insertRow();
		for (const value of row.slice(0, 20)) {
			const cell = node(header && !r ? 'th' : 'td', String(value ?? ''));
			if (cell.tagName === 'TH') cell.scope = 'col';
			tr.append(cell);
		}
		if (row.length > 20) clipped = true;
	}
	if (rows.length > 40 || clipped)
		box.append(
			node('small', 'Review shows up to 40 rows and 20 columns. The file includes the full table.'),
		);
	return box;
}

function wordBlock(block) {
	if (block.type === 'table') return grid(block.rows);
	if (!block.items) return node(block.type === 'paragraph' ? 'p' : 'strong', block.text);
	const list = node(block.type === 'numbered' ? 'ol' : 'ul');
	for (const item of block.items) list.append(node('li', item));
	return list;
}

/** The text of a slide, in reading order. */
export function slideText({ subtitle, byline, figures, columns, quote, steps }) {
	return [
		...(subtitle ? [{ type: 'paragraph', text: subtitle }] : []),
		...(figures ?? []).flatMap(({ value, label, detail }) => [
			{ type: 'heading', text: `${value} ${label}` },
			...(detail ? [{ type: 'paragraph', text: detail }] : []),
		]),
		...(columns ?? []).flatMap(({ heading, bullets }) => [
			{ type: 'heading', text: heading },
			{ type: 'bullets', items: bullets },
		]),
		...(quote
			? [quote.text, quote.attribution].filter(Boolean).map((text) => ({ type: 'paragraph', text }))
			: []),
		...(steps
			? [
					{
						type: 'numbered',
						items: steps.map(({ when, title, detail }) =>
							[when, title, detail].filter(Boolean).join(': '),
						),
					},
				]
			: []),
		...(byline ? [{ type: 'paragraph', text: byline }] : []),
	];
}

function slideDetails(slide) {
	const { chart, table, bullets, notes } = slide;
	const info = node('div');
	info.append(...slideText(slide).map(wordBlock));
	if (bullets?.length) info.append(wordBlock({ type: 'bullets', items: bullets }));
	if (table) info.append(grid(table));
	if (chart)
		info.append(
			grid([
				['Category', ...chart.series.map((s) => s.name)],
				...chart.categories.map((category, i) => [
					category,
					...chart.series.map((s) => s.values[i]),
				]),
			]),
		);
	if (notes) info.append(node('strong', 'Speaker notes'), node('p', notes));
	return info;
}

async function slideRenderer(bytes) {
	const { PptxHandler, exportDeckSvg, reviewSlideLayout } = await import('ooxml-core/pptx');
	const handler = new PptxHandler();
	let data;
	try {
		data = await handler.load(new Uint8Array(bytes).buffer, { eagerDecodeImages: false });
	} finally {
		handler.dispose();
	}
	return async (index, slide) => {
		const { svgs, warnings } = await exportDeckSvg(data, { slideIndices: [index] });
		const img = node('img');
		img.alt = `Slide ${index + 1}. ${slide.title}`;
		img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgs[0]);
		await img.decode();
		const box = node('div');
		const viewport = box.appendChild(node('div', undefined, 'ai-slide-viewport'));
		const zoom = viewport.appendChild(node('button', undefined, 'ai-slide-zoom'));
		zoom.type = 'button';
		zoom.title = 'Enlarge slide';
		zoom.setAttribute('aria-label', `Enlarge slide ${index + 1}. ${slide.title}`);
		zoom.setAttribute('aria-pressed', 'false');
		zoom.append(img);
		zoom.onclick = () => {
			const enlarged = zoom.getAttribute('aria-pressed') !== 'true';
			zoom.setAttribute('aria-pressed', String(enlarged));
			zoom.title = enlarged ? 'Fit slide to preview' : 'Enlarge slide';
			viewport.scrollLeft = 0;
		};
		if (reviewSlideLayout(data.slides[index], data).findings.length)
			box.append(node('p', 'Check the slide edges and text fit in the editor.', 'ai-fit-note'));
		for (const warning of warnings) box.append(node('small', warning.message));
		const labels = [
			(slide.bullets?.length || slideText(slide).length) && 'slide text',
			slide.chart && 'chart data',
			slide.table && 'table values',
			slide.notes && 'speaker notes',
		].filter(Boolean);
		if (labels.length) {
			const more = node('details');
			const last = labels.pop();
			const title = labels.length ? `${labels.join(', ')} and ${last}` : last;
			more.append(node('summary', `View ${title}`), slideDetails(slide));
			box.append(more);
		}
		return box;
	};
}

async function deckSlides({ slides, theme }) {
	const { planPresentation } = await import('../ai-engines.js');
	return (await planPresentation(slides, theme)).map(({ content }) => content);
}

/** Paginate long drafts. A large presentation renders only the requested slide. */
export async function reviewDraft(item, bytes) {
	const view = node('div', undefined, 'ai-draft');
	if (item.type === 'vsdx') {
		const flow = node('ol', undefined, 'ai-draft-flow');
		for (const label of item.steps) flow.append(node('li', label));
		view.append(flow);
		return view;
	}
	const controls = node('div', undefined, 'ai-draft-pager');
	const label = node('strong');
	label.setAttribute('aria-live', 'polite');
	const prev = node('button', 'Previous');
	const next = node('button', 'Next');
	prev.type = next.type = 'button';
	controls.append(prev, label, next);
	const body = node('div', undefined, 'ai-draft-content');
	const slides = item.type === 'pptx';
	const sheet = item.type === 'xlsx';
	const render = slides ? await slideRenderer(await bytes()) : undefined;
	// A long list or table takes several slides. Review what the file holds.
	const deck = slides ? await deckSlides(item) : [];
	const count = slides
		? deck.length
		: sheet
			? item.sheets.length
			: Math.ceil(item.blocks.length / 20);
	if (count > 1 || slides || sheet) view.append(controls);
	if (count === 1) prev.hidden = next.hidden = true;
	view.append(body);

	let index = 0;
	async function show(i) {
		index = i;
		prev.setAttribute('aria-disabled', String(i === 0));
		next.setAttribute('aria-disabled', String(i === count - 1));
		const title = slides ? 'Slide' : sheet ? 'Sheet' : 'Section';
		label.textContent = `${title} ${i + 1} of ${count}${sheet ? ' · ' + item.sheets[i].name : ''}`;
		body.scrollTop = 0;
		if (sheet) body.replaceChildren(grid(item.sheets[i].rows ?? [], false));
		else if (!slides)
			body.replaceChildren(...item.blocks.slice(i * 20, i * 20 + 20).map(wordBlock));
		else {
			body.replaceChildren(node('p', 'Rendering slide...'));
			let content;
			try {
				content = await render(i, deck[i]);
			} catch {
				content = slideDetails(deck[i]);
				content.prepend(node('p', 'Slide preview unavailable.'), node('strong', deck[i].title));
			}
			if (index === i) body.replaceChildren(content);
		}
	}
	prev.onclick = () => index > 0 && show(index - 1);
	next.onclick = () => index + 1 < count && show(index + 1);
	await show(0);
	return view;
}
