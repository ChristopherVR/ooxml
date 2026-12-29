/**
 * The rows of a text in Visio 16 (`partial-formats-native.md`). A `cp`, `pp` or `tp` marker names
 * the row that formats the text after it, but Visio keeps only how long that text is and lays the
 * rows out by their number: a file whose markers are not in rising order shows its formats at other
 * letters than the markers stand at. Visio itself always saves a row for each run, in rising order.
 */
export type TextRowMarker = 'cp' | 'pp' | 'tp';
/** A marker at the place where Visio applies its row. */
export interface TextRowMark {
	marker: TextRowMarker;
	index: string;
}
type Part = ChildNode | string;
interface Mark {
	at: number;
	index: number;
}
type Marks = Partial<Record<TextRowMarker, Mark[]>>;

const markerOf = (node: Part): TextRowMarker | undefined => {
	const name =
		typeof node !== 'string' && node.nodeType === 1 ? (node as Element).localName : undefined;
	return name === 'cp' || name === 'pp' || name === 'tp' ? name : undefined;
};
const literal = (node: Part): string | undefined =>
	typeof node === 'string'
		? node
		: node.nodeType === 3 || node.nodeType === 4
			? (node.nodeValue ?? '')
			: undefined;

/** The markers of each kind and the length of the text; a field counts as one character. */
function marksOf(text: Element): { marks: Marks; length: number } {
	const marks: Marks = {};
	let length = 0;
	for (const node of text.childNodes) {
		const marker = markerOf(node);
		if (marker) {
			const index = (node as Element).getAttribute('IX') ?? '0';
			(marks[marker] ??= []).push({
				at: length,
				index: /^\d{1,10}$/.test(index) ? Number(index) : -1,
			});
		} else length += literal(node)?.length ?? 1;
	}
	return { marks, length };
}

/** Whether markers from the start of the text on name a row that is not a later one. */
function outOfOrder(marks: readonly Mark[]): boolean {
	let last = -1;
	let back = false;
	for (const { index } of marks) {
		if (index < 0) return false;
		back ||= index <= last;
		last = index;
	}
	return back && marks[0]!.at === 0;
}

/** Each row over the length its last marker gives it, in the order of their numbers. */
function byRow(marks: readonly Mark[], length: number): Mark[] {
	const lengths = new Map<number, number>();
	for (const [position, { at, index }] of marks.entries())
		lengths.set(index, (marks[position + 1]?.at ?? length) - at);
	const result: Mark[] = [];
	let at = 0;
	for (const [index, size] of [...lengths].sort((a, b) => a[0] - b[0])) {
		if (size) result.push({ at, index });
		at += size;
	}
	return result;
}

type Rows = readonly (readonly [TextRowMarker, readonly Mark[]])[];
/** The rows of each master text, laid out once for all of its instances. */
export type MasterTextRows = WeakMap<Element, Rows>;

function masterRows(text: Element, known?: MasterTextRows): Rows {
	let rows = known?.get(text);
	if (!rows) {
		const { marks, length } = marksOf(text);
		rows = (Object.entries(marks) as [TextRowMarker, Mark[]][])
			.filter(
				([, from]) => from.length > 1 && from[0]!.at === 0 && from.every(({ index }) => index >= 0),
			)
			.map(([marker, from]) => [marker, byRow(from, length)] as const);
		known?.set(text, rows);
	}
	return rows;
}

/**
 * The parts of `text` with its markers where Visio applies them. `inherited` is the text of the
 * master when the shape has one of its own: a text without any marker keeps the rows of the master,
 * each over as many characters as there. `known` keeps those rows while the masters do not change.
 */
export function textRowParts(
	text: Element,
	inherited?: Element,
	known?: MasterTextRows,
): Iterable<Part | TextRowMark> {
	const { marks, length } = marksOf(text);
	const kinds = Object.keys(marks) as TextRowMarker[];
	const moved: { at: number; mark: TextRowMark }[] = [];
	const replaced = new Set<TextRowMarker>();
	const place = (marker: TextRowMarker, rows: readonly Mark[]) => {
		replaced.add(marker);
		for (const { at, index } of rows) {
			if (at >= length) break;
			moved.push({ at, mark: { marker, index: String(index) } });
		}
	};
	for (const marker of kinds)
		if (outOfOrder(marks[marker]!)) place(marker, byRow(marks[marker]!, length));
	if (inherited && !kinds.length)
		for (const [marker, rows] of masterRows(inherited, known)) place(marker, rows);
	if (!moved.length) return text.childNodes;
	moved.sort((a, b) => a.at - b.at);
	const parts: (Part | TextRowMark)[] = [];
	let next = 0;
	let at = 0;
	for (const node of text.childNodes) {
		const marker = markerOf(node);
		if (marker) {
			if (!replaced.has(marker)) parts.push(node);
			continue;
		}
		const value = literal(node);
		const end = at + (value?.length ?? 1);
		let from = at;
		while (next < moved.length && moved[next]!.at < end) {
			const { at: cut, mark } = moved[next++]!;
			if (cut > from) parts.push(value!.slice(from - at, cut - at));
			from = cut;
			parts.push(mark);
		}
		if (from === at) parts.push(node);
		else parts.push(value!.slice(from - at));
		at = end;
	}
	return parts;
}

/**
 * Put a text with copies of `nodes` in place of `text`. The DOM lists the children of a node again
 * for each one that is taken out or put between others, which a text of many formats cannot afford.
 */
export function replaceText(text: Element, nodes: readonly Node[]): void {
	const next = text.cloneNode(false);
	for (const node of nodes) next.appendChild(node.parentNode ? node.cloneNode(true) : node);
	text.parentNode!.replaceChild(next, text);
}

/** Rewrite a text about to be edited so that its markers stand where Visio applies them. */
export function orderTextRows(text: Element, inherited?: Element): void {
	const parts = textRowParts(text, inherited);
	if (parts === text.childNodes) return;
	const document = text.ownerDocument!;
	const nodes = Array.from(parts, (part) => {
		if (typeof part === 'string') return document.createTextNode(part);
		if (!('marker' in part)) return part;
		const node = document.createElementNS(text.namespaceURI, part.marker);
		node.setAttribute('IX', part.index);
		return node;
	});
	replaceText(text, nodes);
}
