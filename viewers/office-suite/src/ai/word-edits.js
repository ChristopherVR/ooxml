/**
 * The assistant's Word edits: replace the text of a run, make runs bold, italic or underlined, add
 * paragraphs and delete one. Ids and run indexes refer to the document as the request read it, so
 * any edit can be left out without moving the others.
 */
const MAX_PARAGRAPHS = 50;
const MAX_TEXT = 20_000;
const FORMATS = ['bold', 'italic', 'underline'];
const HEADINGS = [1, 2, 3];
const LISTS = ['bullet', 'number'];

const isIndex = (value) => Number.isSafeInteger(value) && value >= 0;
const formatOf = (change) => FORMATS.filter((key) => change[key] !== undefined);

function checkParagraphs(items) {
	if (!Array.isArray(items) || !items.length || items.length > MAX_PARAGRAPHS)
		throw new Error(`An insertion adds 1 to ${MAX_PARAGRAPHS} paragraphs.`);
	for (const item of items) {
		if (typeof item?.text !== 'string' || !item.text.trim())
			throw new Error('Every inserted paragraph needs text.');
		if (item.heading !== undefined && !HEADINGS.includes(item.heading))
			throw new Error('Inserted headings are level 1, 2 or 3.');
		if (item.list !== undefined && !LISTS.includes(item.list))
			throw new Error('An inserted list is "bullet" or "number".');
		if (item.heading && item.list)
			throw new Error('An inserted paragraph is a heading or a list item, not both.');
	}
	if (items.reduce((sum, item) => sum + item.text.length, 0) > MAX_TEXT)
		throw new Error('The inserted text is too long. Ask for a smaller edit.');
}

/** Throws unless `change` has the shape of a Word edit. */
export function validateWordEdit(change) {
	if (typeof change.paragraphId !== 'string' || change.paragraphId.length > 200)
		throw new Error('Invalid edit target.');
	if (change.type === 'word_insert') {
		if (change.position !== undefined && !['before', 'after'].includes(change.position))
			throw new Error('An insertion goes before or after a paragraph.');
		checkParagraphs(change.paragraphs);
	}
	if (change.type === 'word_format') {
		const last = change.lastRunIndex ?? change.runIndex;
		if (!isIndex(change.runIndex) || !isIndex(last) || last < change.runIndex || last > 10_000)
			throw new Error('Invalid edit index.');
		if (!formatOf(change).length || formatOf(change).some((k) => typeof change[k] !== 'boolean'))
			throw new Error('A formatting edit sets bold, italic or underline to true or false.');
	}
}

/** Throws when two edits to one document contradict each other, so neither card would be true. */
export function validateWordEditsTogether(changes) {
	const deleted = new Set();
	const seen = new Set();
	const once = (...parts) => {
		const key = JSON.stringify(parts);
		if (seen.has(key)) throw new Error('Two proposed edits change the same text. Ask again.');
		seen.add(key);
	};
	for (const c of changes) {
		if (c.type === 'word_delete') {
			once(c.documentId, c.paragraphId, 'delete');
			deleted.add(JSON.stringify([c.documentId, c.paragraphId]));
		}
		if (c.type === 'word_run') once(c.documentId, c.paragraphId, c.runIndex, 'text');
		if (c.type === 'word_format')
			for (let run = c.runIndex; run <= (c.lastRunIndex ?? c.runIndex); run++)
				once(c.documentId, c.paragraphId, run, 'format');
	}
	for (const c of changes)
		if (
			['word_run', 'word_format'].includes(c.type) &&
			deleted.has(JSON.stringify([c.documentId, c.paragraphId]))
		)
			throw new Error(
				'A proposed edit changes text in a paragraph another one deletes. Ask again.',
			);
}

/** The core's edit (`DocxEdit` in ooxml-core/automation) for a Word change. */
export function toWordEdit(change) {
	const { paragraphId, runIndex } = change;
	if (change.type === 'word_run')
		return { op: 'setRunText', paragraphId, runIndex, text: change.text };
	if (change.type === 'word_delete') return { op: 'deleteParagraph', paragraphId };
	if (change.type === 'word_insert')
		return {
			op: 'insertParagraphs',
			paragraphId,
			position: change.position ?? 'after',
			paragraphs: change.paragraphs.map(({ text, heading, list }) => ({
				text,
				...(heading && { heading }),
				...(list && { list }),
			})),
		};
	return {
		op: 'formatRuns',
		paragraphId,
		runIndex,
		lastRunIndex: change.lastRunIndex ?? runIndex,
		set: Object.fromEntries(formatOf(change).map((key) => [key, change[key]])),
	};
}

const excerpt = (text) => {
	const line = text.replace(/\s+/gu, ' ').trim();
	return line.length > 60 ? `${line.slice(0, 60).trimEnd()}...` : line;
};
const FORMAT_WORDS = {
	bold: ['bold', 'not bold'],
	italic: ['italic', 'not italic'],
	underline: ['underlined', 'not underlined'],
};
const kindOf = ({ heading, list }) =>
	heading
		? `Heading ${heading}`
		: list === 'bullet'
			? 'Bullet'
			: list === 'number'
				? 'Numbered item'
				: 'Paragraph';

/**
 * What a run holds besides text a person reads, from the core's model of it: a page break or a
 * field leaves no text behind, so the card and the model are told of it.
 */
export function runHolds(run) {
	if (run.break) return `a ${run.break} break`;
	if (run.noteReference) return run.noteReference.kind === 'endnote' ? 'an endnote' : 'a footnote';
	if (run.image) return 'a picture or shape';
	if (run.equation) return 'an equation';
	if (run.field || run.fieldChar || run.formField || run.fieldCode !== undefined) return 'a field';
	return run.symbol || run.symbols ? 'a symbol' : undefined;
}

/** Where a paragraph is: its table cell or its style. */
const whereIs = ({ cell, style }) =>
	cell ? `Table row ${cell.row + 1}, column ${cell.column + 1}` : (style ?? 'Paragraph');

/** What a card shows for a Word change to `paragraph`, as the request read it. */
export function describeWordEdit(change, paragraph) {
	const runs = paragraph.runs.map((run) => run.text);
	const text = runs.join('');
	// A symbol's own character says nothing outside its font.
	const isEmpty = !text.replace(/[\uE000-\uF8FF]/gu, '').trim();
	const holds = [...new Set(paragraph.runs.flatMap((run) => run.holds ?? []))].join(' and ');
	const target = paragraph.runs[change.runIndex]?.holds;
	if (change.type === 'word_run' && target && target !== 'a symbol')
		throw new Error(`The reply puts text in place of ${target}, which is not possible. Ask again.`);
	if (change.type === 'word_run')
		return {
			where: whereIs(paragraph),
			before: text,
			after: runs.map((run, i) => (i === change.runIndex ? change.text : run)).join(''),
		};
	if (change.type === 'word_delete')
		return {
			where: whereIs(paragraph),
			title: !isEmpty
				? 'Delete this paragraph'
				: holds
					? `Delete a paragraph that holds only ${holds}`
					: 'Delete an empty paragraph',
			...(!isEmpty && holds && { note: `It also holds ${holds}.` }),
			before: text,
			after: '',
		};
	if (change.type === 'word_insert') {
		const side = change.position === 'before' ? 'Before' : 'After';
		return {
			where: isEmpty
				? `${side} ${holds ? `a paragraph with ${holds}` : 'an empty paragraph'}`
				: `${side} "${excerpt(text)}"`,
			title: `Insert ${change.paragraphs.length} paragraph${change.paragraphs.length === 1 ? '' : 's'}`,
			lines: change.paragraphs.map((item) => ({ kind: kindOf(item), text: item.text })),
		};
	}
	const words = formatOf(change).map((key) => FORMAT_WORDS[key][change[key] ? 0 : 1]);
	return {
		where: 'Paragraph',
		title: `Make this text ${words.join(' and ')}`,
		quote: runs.slice(change.runIndex, (change.lastRunIndex ?? change.runIndex) + 1).join(''),
	};
}
