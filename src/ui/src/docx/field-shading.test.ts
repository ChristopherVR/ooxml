import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { fieldMarkerNodeSpec, markSpecs, runToInlineNodes } from 'ooxml-core/docx/ui';
import type { DocxDecoration, DocxFieldShading } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core';
import { decorationShading, fieldShading } from './field-shading';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*', attrs: { id: { default: '' } } },
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
	},
	marks: markSpecs,
});
// `Hi ` 1-4, then the simple field `Ann` 4-7, in paragraph p0.
const doc = schema.node('doc', null, [
	schema.node('paragraph', { id: 'p0' }, [
		...runToInlineNodes({ text: 'Hi ' }, schema),
		...runToInlineNodes(
			{ text: 'Ann', field: { instr: 'AUTHOR', simple: true }, fieldInstanceId: 'p0:f0' },
			schema,
		),
	]),
]);
const core = (fieldShading: DocxFieldShading, decorations: DocxDecoration[] = [], at = 2) =>
	({
		view: { state: { doc, selection: { from: at, to: at } } },
		fieldShading,
		decorations,
	}) as unknown as EditorCore;

describe('fieldShading', () => {
	it('shades fields with the field shading class, none when off', () => {
		expect(fieldShading(core('always'))()).toEqual([
			{ from: 4, to: 7, className: 'dve-print-field-shading' },
		]);
		expect(fieldShading(core('never'))()).toEqual([]);
		expect(fieldShading(core('selected'))()).toEqual([]);
		expect(fieldShading(core('selected', [], 5))()).toHaveLength(1);
	});

	it('computes the ranges once per document and option', () => {
		const shading = fieldShading(core('always'));
		expect(shading()).toBe(shading());
	});
});

describe('decorationShading', () => {
	it('gives each box the editor class and the host class, exposed as a part', () => {
		const host = core('never', [
			{ target: { fieldInstanceId: 'p0:f0' }, className: 'to-check' },
			{ target: { paragraphId: 'p9' }, className: 'gone' },
		]);
		const shading = decorationShading(host);
		expect(shading()).toEqual([
			{ from: 4, to: 7, className: 'dve-print-decoration to-check', part: 'to-check' },
		]);
		expect(shading()).toBe(shading());
		expect(decorationShading(core('never'))()).toEqual([]);
	});
});
