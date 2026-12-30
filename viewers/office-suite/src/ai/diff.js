/**
 * What proposed edits replace: `describeChanges` reads the old text and values from the context the
 * request sent, so a card can show exactly that (see change-view.js).
 */
import { describeWordEdit } from './word-edits.js';

/** Refuses an edit of something the model was not shown. */
function requireTarget(target) {
	if (target === undefined)
		throw new Error(
			'An edit refers to a target outside the supplied file context. Ask for a smaller change.',
		);
	return target;
}

/** The paragraph a Word edit targets, as the request read it; refused if the model never saw it. */
function seenParagraph(change, content) {
	const paragraph = content?.paragraphs?.find((p) => p.id === change.paragraphId);
	const last = change.lastRunIndex ?? change.runIndex ?? -1;
	return requireTarget(paragraph && last < paragraph.runs.length ? paragraph : undefined);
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
		if (change.sheetIndex !== undefined) requireTarget(sheet);
		const where = sheet?.name;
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
						// A cell the request left out is not empty: the core's review says what it holds.
						...(known && (old || !content.omitted) && { before: before || '' }),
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
			const element = content?.slides
				?.find((s) => s.index === change.slideIndex)
				?.elements.find((e) => e.id === change.elementId);
			requireTarget(element?.runs?.[change.runIndex]);
			const runs = element.runs.map((r) => r.text);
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
				where: `Page ${requireTarget(page).name}`,
				before: requireTarget(find(page.shapes)).text ?? '',
				after: change.text,
			};
		}
		throw new Error('The proposed operation does not match the file type.');
	});
}
