import JSZip from 'jszip';
import { Schema, Slice } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { expect, it } from 'vitest';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { loadDocx, type Paragraph, type TextRun } from '../index';
import { equivalentBlocks } from '../equivalent-blocks';
import { fieldMarkerNodeSpec } from './break-note-schema';
import { fieldClipboardSlice } from './field-clipboard';
import { selectedField } from './field-atomic';
import { revealRange } from './reveal-range';
import { appendInlineNode, runToInlineNodes } from './run-adapter';
import { markSpecs } from './schema-marks';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*', attrs: { id: { default: '' } } },
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
	},
	marks: markSpecs,
});
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const marker = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const code = (instr: string) =>
	`<w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;

/** `To {QUOTE ab{PAGE 1}}.` as Word writes it: complex fields, the PAGE one nested in the result. */
async function loaded(
	field = `${marker('begin')}${code(' QUOTE ')}${marker('separate')}${text('ab')}${marker('begin')}${code(' PAGE ')}${marker('separate')}${text('1')}${marker('end')}${marker('end')}`,
): Promise<Paragraph> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p>${text('To ')}${field}${text('.')}</w:p><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return model.blocks[0] as Paragraph;
}
const docOf = (paragraph: Paragraph) =>
	schema.node('doc', null, [
		schema.node(
			'paragraph',
			{ id: paragraph.id },
			paragraph.runs.flatMap((run) => runToInlineNodes(run, schema)),
		),
	]);
const runsOf = (doc: ProseMirrorNode): TextRun[] => {
	const runs: TextRun[] = [];
	doc.firstChild!.forEach((child) => appendInlineNode(runs, child));
	return runs;
};
// Positions: `To ` 1-4, QUOTE begin 4, its code 5, separate 6, `ab` 7-9, PAGE begin 9, code 10,
// separate 11, `1` 12, PAGE end 13, QUOTE end 14, `.` 15.

it('reports a loaded complex field with its id, the outer one for a nested field', async () => {
	const doc = docOf(await loaded());
	const state = EditorState.create({ doc, selection: TextSelection.create(doc, 12) });
	expect(selectedField(state)).toEqual({
		instruction: 'QUOTE',
		paragraphId: 'p0',
		runIndex: 1,
		fieldInstanceId: 'p0:field-0',
	});
});

it('reveals a loaded complex field from its begin to its end, a nested one too', async () => {
	const doc = docOf(await loaded());
	expect(revealRange(doc, { fieldInstanceId: 'p0:field-0' })).toEqual({ from: 4, to: 15 });
	expect(revealRange(doc, { fieldInstanceId: 'p0:field-1' })).toEqual({ from: 9, to: 14 });
});

it('keeps the ids through the editor and as the result is edited', async () => {
	const paragraph = await loaded();
	const doc = docOf(paragraph);
	// The editor gives back the runs it was given (applyDocumentModel, then the model it reports).
	expect(runsOf(doc)).toEqual(paragraph.runs);
	const edited = EditorState.create({ doc }).tr.insertText('X', 8).doc;
	const result = runsOf(edited).find((run) => run.text === 'aXb');
	expect(result).toMatchObject({ field: { instr: 'QUOTE' }, fieldInstanceId: 'p0:field-0' });
	expect(revealRange(edited, { fieldInstanceId: 'p0:field-0' })).toEqual({ from: 4, to: 16 });
});

it('gives a copied complex field no id, so that a pasted copy never shares one', async () => {
	const doc = docOf(await loaded());
	const copied = fieldClipboardSlice(new Slice(doc.slice(4, 15).content, 0, 0));
	const runs: TextRun[] = [];
	copied.content.forEach((node) => appendInlineNode(runs, node));
	// Both fields stay whole: three markers each.
	expect(runs.filter((run) => run.fieldChar).length).toBe(6);
	expect(runs.some((run) => run.fieldInstanceId)).toBe(false);
});

it('gives an empty run of a field no id, so the paragraph is unchanged without it', async () => {
	// A table of contents entry's PAGEREF as Word writes it: a run with only properties before
	// the separator. The editor leaves it out; the paragraph must still keep its source XML.
	const empty = '<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr></w:r>';
	const paragraph = await loaded(
		`${marker('begin')}${code(' PAGEREF _Toc1 \\h ')}${empty}${marker('separate')}${text('3')}${marker('end')}`,
	);
	const run = paragraph.runs.find((item) => item.noProof);
	expect(run).toMatchObject({ text: '' });
	expect(run?.fieldInstanceId).toBeUndefined();
	const back = { ...paragraph, runs: runsOf(docOf(paragraph)) };
	expect(back.runs).toHaveLength(paragraph.runs.length - 1);
	expect(equivalentBlocks(back, paragraph)).toBe(true);
});
