/**
 * Before-and-after views of proposed edits. `describeChanges` reads the old text and values from
 * the context the request sent, so a card can show exactly what each edit replaces; `wordDiff`
 * marks the words removed and added.
 */
import { describeWordEdit } from './word-edits.js';

/** The paragraph a Word edit targets, as the request read it; refused if the model never saw it. */
function seenParagraph(change, content) {
	const paragraph = content?.paragraphs?.find((p) => p.id === change.paragraphId);
	const last = change.lastRunIndex ?? change.runIndex ?? -1;
	if (!paragraph || last >= paragraph.runs.length)
		throw new Error('The reply edits text it was not shown in the document. Ask again.');
	return paragraph;
}

/**
 * Follows a workbook's sheets through the edits of a reply, so each is labelled with the sheet it
 * means. Values are left to the core's review once an earlier edit may have moved or changed them.
 */
function workbookDescriber(content) {
	const sheets = (content?.sheets ?? []).map((sheet) => ({ ...sheet }));
	let count = content?.sheetCount ?? 0;
	let stale = false;
	return (change) => {
		const sheet = sheets.find((s) => s.index === change.sheetIndex);
		const where = sheet?.name ?? `Sheet ${change.sheetIndex + 1}`;
		if (change.type === 'cells') {
			const known = sheet && !stale;
			stale = true;
			return {
				where,
				cells: change.cells.map((cell) => {
					const old = known && sheet.cells.find((c) => c.address === cell.address.toUpperCase());
					const before = old && (old.formula ? `=${old.formula}` : String(old.value ?? ''));
					return {
						address: cell.address,
						after: cell.input,
						...(known && { before: before || '' }),
					};
				}),
			};
		}
		stale = true;
		if (change.op === 'addSheet') {
			const adds = count++;
			sheets.push({ index: adds, name: change.name, cells: [] });
			return { where: 'Workbook', fixed: true, adds };
		}
		if (change.op === 'setName') return { where: 'Workbook', fixed: true };
		if (change.op !== 'renameSheet') return { where };
		if (sheet) sheet.name = change.name;
		return { where, ...(sheet && { before: where }) };
	};
}

/** Old and new text for each proposed change, resolved against the files the request read. */
export function describeChanges(changes, files) {
	const workbooks = new Map();
	return changes.map((change) => {
		const content = files.find((f) => f.id === change.documentId)?.content;
		if (change.type.startsWith('word_'))
			return describeWordEdit(change, seenParagraph(change, content));
		if (change.type === 'cells' || change.type === 'workbook') {
			if (!workbooks.has(change.documentId))
				workbooks.set(change.documentId, workbookDescriber(content));
			return workbooks.get(change.documentId)(change);
		}
		if (change.type === 'slide_run') {
			const element = content?.slides?.[change.slideIndex]?.elements.find(
				(e) => e.id === change.elementId,
			);
			const runs = element?.runs?.map((r) => r.text) ?? [];
			const after = runs.map((text, i) => (i === change.runIndex ? change.text : text));
			return {
				where: `Slide ${change.slideIndex + 1}`,
				before: runs.join(''),
				after: after.join(''),
			};
		}
		if (change.type === 'shape_text') {
			const page = content?.pages?.find((p) => p.id === change.pageId);
			const find = (shapes) => {
				for (const shape of shapes ?? []) {
					if (shape.id === change.shapeId) return shape;
					const child = find(shape.children);
					if (child) return child;
				}
			};
			return {
				where: page ? `Page ${page.name}` : 'Shape',
				before: find(page?.shapes)?.text ?? '',
				after: change.text,
			};
		}
		throw new Error('The proposed operation does not match the file type.');
	});
}

/**
 * The cells a spreadsheet edit changes beyond those typed into, from `reviewSpreadsheet`: formulas
 * the workbook recalculates and spilled ranges. Empty when there are none.
 */
export function effectsView({ effects, more }) {
	const box = document.createElement('div');
	box.className = 'ai-effects';
	if (!effects.length && !more) return box;
	const total = effects.length + more;
	box.append(
		Object.assign(document.createElement('p'), {
			textContent: `Also changes ${more ? `more than ${effects.length}` : total} other cell${total === 1 ? '' : 's'}, recalculated by the workbook:`,
		}),
	);
	const table = box.appendChild(document.createElement('table'));
	table.className = 'ai-cell-diff';
	table.innerHTML = '<thead><tr><th>Cell</th><th>Now</th><th>After</th></tr></thead>';
	const body = table.appendChild(document.createElement('tbody'));
	const sheets = new Set(effects.map((effect) => effect.where)).size;
	for (const effect of effects) {
		const row = body.appendChild(document.createElement('tr'));
		row.appendChild(document.createElement('td')).textContent =
			sheets > 1 ? `${effect.where}!${effect.address}` : effect.address;
		row
			.appendChild(document.createElement('td'))
			.append(Object.assign(document.createElement('del'), { textContent: effect.before }));
		row
			.appendChild(document.createElement('td'))
			.append(Object.assign(document.createElement('ins'), { textContent: effect.after }));
	}
	return box;
}

const tokens = (text) => String(text).match(/\s+|[^\s]+/gu) ?? [];

/** A fragment showing `before` turned into `after`, with removed and added words marked. */
export function wordDiff(before, after) {
	const a = tokens(before),
		b = tokens(after);
	const out = document.createDocumentFragment();
	const push = (tag, text) => {
		if (!text) return;
		const last = out.lastChild;
		if (last && (last.nodeName.toLowerCase() === tag || (tag === '#text' && last.nodeType === 3)))
			last.textContent += text;
		else
			out.append(
				tag === '#text'
					? document.createTextNode(text)
					: Object.assign(document.createElement(tag), { textContent: text }),
			);
	};
	// Long texts skip the table and show a plain replacement.
	if (a.length * b.length > 250_000) {
		push('del', before);
		push('ins', after);
		return out;
	}
	const table = Array.from({ length: a.length + 1 }, () => new Uint16Array(b.length + 1));
	for (let i = a.length - 1; i >= 0; i--)
		for (let j = b.length - 1; j >= 0; j--)
			table[i][j] =
				a[i] === b[j] ? table[i + 1][j + 1] + 1 : Math.max(table[i + 1][j], table[i][j + 1]);
	let i = 0,
		j = 0;
	while (i < a.length || j < b.length) {
		if (i < a.length && j < b.length && a[i] === b[j]) {
			push('#text', a[i]);
			i++;
			j++;
		} else if (i < a.length && (j === b.length || table[i + 1][j] >= table[i][j + 1]))
			push('del', a[i++]);
		else push('ins', b[j++]);
	}
	return out;
}
