import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createDocxFromOutline } from 'ooxml-core/automation';
import { editWord, inspect, prepareChanges, validateChanges } from '../ai-operations.js';
import { describeChanges } from './diff.js';
import { parseReply, systemPrompt } from './protocol.js';

const ref = { id: 'w1', kind: 'docx', name: 'brief.docx', revision: 1 };
const word = (type, paragraphId, rest) => ({ documentId: 'w1', type, paragraphId, ...rest });
const brief = async () => ({
	...ref,
	bytes: await createDocxFromOutline([
		{ type: 'heading', level: 1, text: 'Brief' },
		{ type: 'paragraph', text: 'Opening line.' },
		{ type: 'paragraph', text: 'Remove me.' },
		{ type: 'paragraph', text: 'Closing line.' },
	]),
});
const texts = async (doc) =>
	(await inspect(doc)).paragraphs.map((p) => p.runs.map((run) => run.text).join(''));
const idOf = async (doc, text) =>
	(await inspect(doc)).paragraphs.find((p) => p.runs.map((run) => run.text).join('') === text).id;

test('Word edits apply together against the ids the request read', async () => {
	const doc = await brief();
	const changes = [
		word('word_insert', await idOf(doc, 'Opening line.'), {
			paragraphs: [
				{ text: 'Next steps', heading: 2 },
				{ text: 'Book the venue', list: 'bullet' },
			],
		}),
		word('word_delete', await idOf(doc, 'Remove me.')),
		word('word_format', await idOf(doc, 'Closing line.'), { runIndex: 0, bold: true }),
		word('word_run', await idOf(doc, 'Closing line.'), { runIndex: 0, text: 'The end.' }),
	];
	validateChanges(changes, [ref]);
	const [next] = await prepareChanges(changes, [doc]);
	assert.equal(next.revision, 2);
	assert.deepEqual(await texts(next), [
		'Brief',
		'Opening line.',
		'Next steps',
		'Book the venue',
		'The end.',
	]);
	const { inspectDocx } = await import('ooxml-core/automation');
	const last = (await inspectDocx(next.bytes)).blocks.at(-1);
	assert.match(JSON.stringify(last), /"bold":true/);
	// Shown in the document, the same edits are tracked changes: nothing is saved over the original.
	const { acceptDocxRevisions } = await import('ooxml-core/automation');
	const { loadDocx, rejectAllRevisions } = await import('ooxml-core/docx');
	const tracked = await editWord(changes, doc, { asSuggestions: true });
	const loaded = await loadDocx(tracked);
	const rejected = { ...doc, bytes: await loaded.save(rejectAllRevisions(loaded.model)) };
	const accepted = { ...doc, bytes: (await acceptDocxRevisions(tracked)).bytes };
	assert.deepEqual(await texts(rejected), await texts(doc));
	assert.deepEqual(await texts(accepted), await texts(next));
});

test('a card says what each Word edit does, and refuses text the request never read', async () => {
	const doc = await brief();
	const files = [{ id: 'w1', content: await inspect(doc) }];
	const opening = await idOf(doc, 'Opening line.');
	assert.deepEqual(
		describeChanges(
			[
				word('word_insert', opening, {
					position: 'before',
					paragraphs: [{ text: 'A', heading: 1 }],
				}),
				word('word_delete', opening),
				word('word_format', opening, { runIndex: 0, bold: true, italic: false }),
				word('word_run', opening, { runIndex: 0, text: 'New line.' }),
			],
			files,
		),
		[
			{
				where: 'Before "Opening line."',
				title: 'Insert 1 paragraph',
				lines: [{ kind: 'Heading 1', text: 'A' }],
			},
			{ where: 'Paragraph', title: 'Delete this paragraph', before: 'Opening line.', after: '' },
			{
				where: 'Paragraph',
				title: 'Make this text bold and not italic',
				quote: 'Opening line.',
			},
			{ where: 'Paragraph', before: 'Opening line.', after: 'New line.' },
		],
	);
	assert.throws(
		() => describeChanges([word('word_delete', 'p99')], files),
		/outside the supplied file context/,
	);
	assert.throws(
		() => describeChanges([word('word_format', opening, { runIndex: 7, bold: true })], files),
		/outside the supplied file context/,
	);
});

test('badly formed and contradictory Word edits are refused', () => {
	const refused = [
		[[word('word_insert', 'p1', { paragraphs: [] })], /1 to 50 paragraphs/],
		[[word('word_insert', 'p1', { paragraphs: [{ text: ' ' }] })], /needs text/],
		[[word('word_insert', 'p1', { paragraphs: [{ text: 'A', heading: 7 }] })], /level 1, 2 or 3/],
		[[word('word_insert', 'p1', { position: 'inside', paragraphs: [{ text: 'A' }] })], /before or/],
		[[word('word_insert', 'p1', { paragraphs: [{ text: 'a'.repeat(20_001) }] })], /too long/],
		[[word('word_format', 'p1', { runIndex: 0 })], /bold, italic or underline/],
		[[word('word_format', 'p1', { runIndex: 2, lastRunIndex: 1, bold: true })], /edit index/],
		[[word('word_delete', 5)], /edit target/],
		[
			[word('word_delete', 'p1'), word('word_run', 'p1', { runIndex: 0, text: 'x' })],
			/another one deletes/,
		],
		[
			[
				word('word_format', 'p1', { runIndex: 0, lastRunIndex: 2, bold: true }),
				word('word_format', 'p1', { runIndex: 1, italic: true }),
			],
			/change the same text/,
		],
		[[{ ...word('word_delete', 'p1'), type: 'cells' }], /does not match the file type/],
	];
	for (const [changes, why] of refused) assert.throws(() => validateChanges(changes, [ref]), why);
});

test('every edit the prompt shows is one the suite accepts', () => {
	const prompt = systemPrompt({}, { editFiles: true });
	const refs = { word: 'docx', cells: 'xlsx', workb: 'xlsx', slide: 'pptx', shape: 'vsdx' };
	const shown = prompt.match(
		/^\{(?:"documentId":"file-id",)?"type":"(?:word_|cells|workbook|slide_|shape_).*?\}(?=$| \(| with)/gmu,
	);
	assert.equal(shown.length, 8);
	for (const json of shown) {
		const { actions } = parseReply(`Done.\n\`\`\`ooxml-actions\n{"changes":[${json}]}\n\`\`\``);
		const [change] = actions.changes;
		for (const item of change.paragraphs ?? []) item.text = 'Text';
		const kind = refs[change.type.split('_')[0].slice(0, 5)];
		validateChanges([{ ...change, documentId: 'x' }], [{ id: 'x', kind }]);
	}
});
