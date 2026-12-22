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

it('selects the text a finding quotes, past the objects before it', () => {
	const text = { kind: 'text', paragraphId: 'b', color: '#cccccc', background: '#ffffff' } as const;
	const selection = accessibilitySelection(doc, issue({ ...text, text: 'pale' }))!;
	expect(doc.textBetween(selection.from, selection.to)).toBe('pale');
	const whole = accessibilitySelection(doc, issue({ ...text, text: 'GONE' }))!;
	expect(doc.textBetween(whole.from, whole.to)).toBe('pale text');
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
