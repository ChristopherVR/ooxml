// Splitting delimited text (RFC 4180) into rows of fields, without the workbook model, so a reader
// that only wants the rows (Word's mail merge) does not load it. `csv.ts` re-exports it.

export interface CsvOptions {
	/** Field delimiter; detected from the text when omitted. */
	delimiter?: string;
	/** Optional bounds for callers reading an interactive data source. */
	maxRows?: number;
	maxColumns?: number;
}

const CANDIDATES = [',', ';', '\t'] as const;

/** Counts each candidate delimiter outside quotes, line by line, over the first lines of `text`. */
function delimiterCounts(text: string, maxLines = 20): Map<string, number[]> {
	const counts = new Map<string, number[]>(CANDIDATES.map((d) => [d, [0]]));
	let quoted = false;
	let lines = 1;
	for (let i = 0; i < text.length && lines <= maxLines; i++) {
		const char = text[i];
		if (char === '"') quoted = !quoted;
		else if (!quoted && (char === '\n' || char === '\r')) {
			if (char === '\r' && text[i + 1] === '\n') i++;
			if (i + 1 >= text.length) break;
			lines++;
			for (const list of counts.values()) list.push(0);
		} else if (!quoted) {
			const list = counts.get(char ?? '');
			if (list) list[list.length - 1] = (list[list.length - 1] ?? 0) + 1;
		}
	}
	return counts;
}

/**
 * The delimiter that splits the most lines into the same, non-zero number of fields. On a tie,
 * tab beats semicolon beats comma: a consistent semicolon or tab is the separator, while commas
 * then are usually decimal separators or text.
 */
export function detectDelimiter(text: string): string {
	const preference = ['\t', ';', ','];
	let best = { delimiter: ',', score: 0 };
	for (const [delimiter, list] of delimiterCounts(text)) {
		const tally = new Map<number, number>();
		for (const count of list) if (count > 0) tally.set(count, (tally.get(count) ?? 0) + 1);
		const score = Math.max(0, ...tally.values());
		const better =
			score > best.score ||
			(score === best.score &&
				score > 0 &&
				preference.indexOf(delimiter) < preference.indexOf(best.delimiter));
		if (better) best = { delimiter, score };
	}
	return best.delimiter;
}

/** Removes a UTF-8 byte-order mark decoded as U+FEFF. */
const stripBom = (text: string): string => (text.charCodeAt(0) === 0xfeff ? text.slice(1) : text);

/** Parses CSV text into rows of fields. A trailing line break does not add an empty row. */
export function parseCsv(input: string, options: CsvOptions = {}): string[][] {
	const text = stripBom(input);
	const delimiter = options.delimiter ?? detectDelimiter(text);
	const rows: string[][] = [];
	let row: string[] = [];
	let field = '';
	let quoted = false;
	let fieldStarted = false;
	const pushField = () => {
		if (options.maxColumns !== undefined && row.length >= options.maxColumns)
			throw new RangeError('Too many delimited text columns.');
		row.push(field);
	};
	const pushRow = () => {
		if (options.maxRows !== undefined && rows.length >= options.maxRows)
			throw new RangeError('Too many delimited text rows.');
		pushField();
		rows.push(row);
	};
	for (let i = 0; i < text.length; i++) {
		const char = text[i] ?? '';
		if (quoted) {
			if (char === '"') {
				if (text[i + 1] === '"') {
					field += '"';
					i++;
				} else quoted = false;
			} else field += char;
			continue;
		}
		if (char === '"' && !fieldStarted) {
			quoted = true;
			fieldStarted = true;
		} else if (text.startsWith(delimiter, i)) {
			pushField();
			field = '';
			fieldStarted = false;
			i += delimiter.length - 1;
		} else if (char === '\n' || char === '\r') {
			if (char === '\r' && text[i + 1] === '\n') i++;
			pushRow();
			row = [];
			field = '';
			fieldStarted = false;
		} else {
			field += char;
			fieldStarted = true;
		}
	}
	if (fieldStarted || field !== '' || row.length > 0) pushRow();
	return rows;
}
