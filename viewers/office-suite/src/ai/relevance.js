/**
 * What to keep when the attached files do not fit in one request: the parts that share the most
 * telling words with the question, instead of only the start of each file. It runs on the device
 * and compares words; it does not judge meaning, so a request says what was left out.
 */
const words = (text) => {
	if (globalThis.Intl?.Segmenter) {
		const found = [];
		for (const part of new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text))
			if (part.isWordLike) found.push(part.segment);
		return found;
	}
	return text.match(/[\p{L}\p{N}]+/gu) ?? [];
};

/** The words of a question worth looking for. A plural finds its singular too. */
export function searchTerms(prompt) {
	const terms = words(prompt.toLowerCase())
		.map((w) => (/^[a-z]{4,}s$/u.test(w) ? w.slice(0, -1) : w))
		.filter((w) => w.length > 2 || /[^a-z]/u.test(w));
	return [...new Set(terms)].slice(0, 40);
}

const SKIP = new Set(['id', 'style', 'type', 'tableId', 'kind']);
/** The text of a paragraph, slide, page or cell, without its ids. */
export function textOf(value) {
	if (typeof value === 'string' || typeof value === 'number') return `${value}\n`;
	if (Array.isArray(value)) return value.map(textOf).join('');
	if (!value || typeof value !== 'object') return '';
	return Object.entries(value)
		.map(([key, v]) => (SKIP.has(key) ? '' : textOf(v)))
		.join('');
}

/**
 * Scores texts against a question. A word that is in few of `texts` counts for more than one that
 * is almost everywhere ("the", or a product name on every slide).
 */
export function scorer(prompt, texts) {
	const lower = texts.map((t) => t.toLowerCase());
	const weights = searchTerms(prompt)
		.map((term) => [term, lower.reduce((n, t) => n + t.includes(term), 0)])
		.filter(([, count]) => count)
		.map(([term, count]) => [term, Math.log(1 + texts.length / count)]);
	return (text) => {
		const at = text.toLowerCase();
		return weights.reduce((sum, [term, weight]) => sum + (at.includes(term) ? weight : 0), 0);
	};
}

/**
 * How much each item of a list matters: what the user selected first, then what matches, the
 * items beside a match (a heading over it, the line after it), and headings so a long document
 * keeps its outline. Equal items keep their order.
 */
export function ranks(list, score, selected = () => false) {
	const own = list.map((item) => score(textOf(item)));
	const top = own.reduce((a, b) => Math.max(a, b), 0) || 1;
	return list.map((item, i) => {
		if (selected(item)) return Infinity;
		const beside = 0.4 * Math.max(own[i - 1] ?? 0, own[i + 1] ?? 0);
		const outline = /heading|title/iu.test(item.style ?? '') ? top * 0.1 : 0;
		return Math.max(own[i], beside, outline);
	});
}

/** The same for the cells of a sheet, judged a row at a time; the first row names the columns. */
export function cellRanks(cells, score, selected = () => false) {
	const rows = new Map();
	for (const cell of cells) {
		const row = /\d+$/u.exec(cell.address)[0];
		rows.set(row, (rows.get(row) ?? '') + textOf(cell));
	}
	const scores = new Map([...rows].map(([row, text]) => [row, score(text)]));
	const top = [...scores.values()].reduce((a, b) => Math.max(a, b), 0) || 1;
	const [header] = rows.keys();
	return cells.map((cell) => {
		if (selected(cell)) return Infinity;
		const row = /\d+$/u.exec(cell.address)[0];
		return row === header ? top : scores.get(row);
	});
}

/**
 * Splits `total` characters over files of these sizes. A file that needs less than its share
 * passes the rest on; one without a match gets a quarter of the share of one that has some.
 */
export function shares(files, total) {
	const weigh = files.some((f) => f.matches) ? (f) => (f.matches ? 1 : 0.25) : () => 1;
	const out = new Map();
	let left = total;
	let open = files.map((f) => ({ ...f, weight: weigh(f) }));
	while (open.length) {
		const sum = open.reduce((n, f) => n + f.weight, 0);
		const small = open.filter((f) => f.size <= (left * f.weight) / sum);
		if (!small.length) {
			for (const f of open) out.set(f.id, Math.floor((left * f.weight) / sum));
			break;
		}
		for (const f of small) {
			out.set(f.id, f.size);
			left -= f.size;
		}
		open = open.filter((f) => !out.has(f.id));
	}
	return out;
}
