import { expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import type { ContentControl, ContentControlLock } from '../content-control-model';
import type { TextRun } from '../model';
import { markSpecs } from './schema-marks';
import { runToInlineNodes } from './run-adapter';
import { editableControlRanges } from './editable-control-ranges';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: {
			content: 'inline*',
			attrs: { id: { default: '' }, contentControl: { default: null } },
		},
		text: { group: 'inline' },
	},
	marks: markSpecs,
});
const control = (id: string, lock?: ContentControlLock): ContentControl => ({
	id,
	level: 'inline',
	kind: 'richText',
	...(lock && { lock }),
});
const paragraph = (runs: TextRun[], contentControl: ContentControl | null = null) =>
	schema.node(
		'paragraph',
		{ contentControl: contentControl && { ...contentControl, level: 'block' } },
		runs.flatMap((run) => runToInlineNodes(run, schema)),
	);

it('keeps controls without a lock or with sdtLocked, drops content-locked ones', () => {
	// Positions: Ref 1-4, Title 4-9, Topic 9-14, Tag 14-17.
	const doc = schema.node('doc', null, [
		paragraph([
			{ text: 'Ref', contentControl: control('1') },
			{ text: 'Title', contentControl: control('2', 'contentLocked') },
			{ text: 'Topic', contentControl: control('3', 'sdtLocked') },
			{ text: 'Tag', contentControl: control('4', 'sdtContentLocked') },
		]),
	]);
	expect(editableControlRanges(doc)).toEqual([
		{ from: 1, to: 4 },
		{ from: 9, to: 14 },
	]);
});

it('leaves out an open control inside a locked one, and a locked one inside an open one', () => {
	const doc = schema.node('doc', null, [
		// A locked block control around a paragraph holding an open inline control: 0-6.
		paragraph([{ text: 'Name', contentControl: control('1') }], control('10', 'contentLocked')),
		// An open block control around a paragraph holding a locked inline control: 6-19, Tag 11-14.
		paragraph(
			[
				{ text: 'See ' },
				{ text: 'Tag', contentControl: control('2', 'sdtContentLocked') },
				{ text: ' now' },
			],
			control('11'),
		),
	]);
	expect(editableControlRanges(doc)).toEqual([
		{ from: 6, to: 11 },
		{ from: 14, to: 19 },
	]);
});

it('gives one range for nested open controls and nothing without controls', () => {
	const doc = schema.node('doc', null, [
		paragraph([{ text: 'Hi ' }, { text: 'Ann', contentControl: control('1') }], control('10')),
	]);
	expect(editableControlRanges(doc)).toEqual([{ from: 0, to: 8 }]);
	expect(editableControlRanges(schema.node('doc', null, [paragraph([{ text: 'Plain' }])]))).toEqual(
		[],
	);
});
