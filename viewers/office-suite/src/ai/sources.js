/**
 * The places a reply cites. A model names one as a Markdown link, `[Budget!B7](source:<file>/0!B7)`,
 * built from the ids in the source data. A link works only when the request really read that
 * place; any other stays plain text, so a citation never points somewhere the model made up.
 */
const LINK = /\]\((source:[^)\s]+)\)/gu;
const RANGE = /^([A-Z]*)(\d*)(?::([A-Z]*)(\d*))?$/u;

const column = (letters) => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const between = (value, a, b) => value >= Math.min(a, b) && value <= Math.max(a, b);

/** Whether an address lies in `B2`, `B2:C5`, `A:A`, `1:3` or several of them with commas. */
export function cellsIn(ref) {
	const areas = ref.split(',').flatMap((part) => {
		const [found, c1, r1, c2 = c1, r2 = r1] = RANGE.exec(part.trim().toUpperCase()) ?? [];
		if (!found) return [];
		return [
			(col, row) =>
				(!c1 || between(col, column(c1), column(c2))) &&
				(!r1 || between(row, Number(r1), Number(r2))),
		];
	});
	return (address) => {
		const [, letters, row] = /^([A-Z]+)(\d+)$/u.exec(address) ?? [];
		return Boolean(row) && areas.some((inside) => inside(column(letters), Number(row)));
	};
}

function cellsTarget(place, { sheets = [] }) {
	const [, index, range] = /^(\d+)!([A-Z]{1,3}\d{1,7}(?::[A-Z]{1,3}\d{1,7})?)$/iu.exec(place) ?? [];
	const sheet = range && sheets.find((s) => s.index === Number(index));
	const inside = sheet && cellsIn(range);
	if (!inside || !sheet.cells.some((cell) => inside(cell.address))) return;
	const address = range.toUpperCase();
	return {
		where: `${sheet.name}!${address}`,
		target: { type: 'cells', sheetIndex: sheet.index, cells: [{ address }] },
	};
}

function slideTarget(place, { slides = [] }) {
	const [index, ...rest] = place.split('/');
	const elementId = rest.join('/');
	const slide = slides.find((s) => String(s.index) === index);
	if (!slide || (elementId && !slide.elements?.some((e) => e.id === elementId))) return;
	return {
		where: `slide ${slide.index + 1}`,
		target: { type: 'slide', slideIndex: slide.index, ...(elementId && { elementId }) },
	};
}

const holds = (shapes = [], id) => shapes.some((s) => s.id === id || holds(s.children, id));

function shapeTarget(place, { pages = [] }) {
	const [pageId, ...rest] = place.split('/');
	const page = pages.find((p) => p.id === pageId);
	const shapeId = rest.join('/');
	if (!page || !holds(page.shapes, shapeId)) return;
	return {
		where: page.name || 'this shape',
		target: { type: 'shape_text', pageId, shapeId },
	};
}

const targets = {
	xlsx: cellsTarget,
	pptx: slideTarget,
	vsdx: shapeTarget,
	docx: (place, { paragraphs = [] }) =>
		paragraphs.some((p) => p.id === place) && {
			where: 'this passage',
			target: { type: 'paragraph', paragraphId: place },
		},
};

/** The working links of a reply: `{ [href]: { id, revision, target, title } }`. */
export function collectSources(text, files) {
	const found = {};
	for (const [, href] of text.matchAll(LINK)) {
		let place;
		try {
			place = decodeURIComponent(href.slice(7));
		} catch {
			continue;
		}
		const cut = place.indexOf('/');
		const file = files.find((f) => f.id === place.slice(0, cut));
		const hit = file && targets[file.kind](place.slice(cut + 1), file.content);
		if (hit)
			found[href] = {
				id: file.id,
				revision: file.revision,
				target: hit.target,
				title: `Open ${file.name} at ${hit.where}`,
			};
	}
	return found;
}
