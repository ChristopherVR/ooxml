import { NodeSelection } from 'prosemirror-state';
import { expect, it } from 'vitest';
import type { AccessibilityIssue, AccessibilityLocation } from 'ooxml-core/docx';
import { accessibilitySelection } from './accessibility-targets';
import { accessibilityText } from './locales/accessibility';
import { schema } from './schema';

const paragraph = (id: string, ...content: Parameters<typeof schema.node>[2][]) =>
	schema.node('paragraph', { id }, content as never);
const doc = schema.node('doc', null, [
	paragraph('a', schema.text('First')),
	paragraph(
		'b',
		schema.node('image', { drawingName: 'One' }),
		schema.text('pale text'),
		schema.node('image', { drawingName: 'Two' }),
	),
]);
const issue = (location: AccessibilityLocation): AccessibilityIssue => ({
	rule: 'low-contrast',
	severity: 'warning',
	location,
});

it('selects the object a finding counts to', () => {
	const selection = accessibilitySelection(
		doc,
		issue({ kind: 'drawing', paragraphId: 'b', index: 1 }),
	);
	expect(selection).toBeInstanceOf(NodeSelection);
	expect((selection as NodeSelection).node.attrs.drawingName).toBe('Two');
});

it('selects the box a finding inside a text box names', () => {
	const selection = accessibilitySelection(
		doc,
		issue({ kind: 'textBox', paragraphId: 'b', index: 0 }),
	);
	expect((selection as NodeSelection).node.attrs.drawingName).toBe('One');
});

it('selects the text a finding places, not the same words before it', () => {
	const colors = { color: '#cccccc', background: '#ffffff' };
	const same = schema.node('doc', null, [
		paragraph('b', schema.node('image'), schema.text('pale then pale')),
	]);
	const at = (offset: number, length: number) =>
		accessibilitySelection(
			same,
			issue({ kind: 'text', paragraphId: 'b', text: 'pale', offset, length, ...colors }),
		)!;
	expect([at(11, 4).from, at(11, 4).to]).toEqual([12, 16]);
	expect(same.textBetween(12, 16)).toBe('pale');
	// A place past the end, in a document edited since, stays inside the paragraph.
	expect(at(40, 4).to).toBe(16);
});

it('selects nothing for a place the document no longer has', () => {
	const gone = issue({ kind: 'drawing', paragraphId: 'c', index: 0 });
	expect(accessibilitySelection(doc, gone)).toBeUndefined();
	expect(accessibilitySelection(doc, issue({ kind: 'document' }))).toBeUndefined();
});

it('words the pane in the editor language', () => {
	expect(accessibilityText('en', 'Errors ({count})', { count: 2 })).toBe('Errors (2)');
	expect(accessibilityText('de', 'Errors ({count})', { count: 2 })).toBe('Fehler (2)');
});
