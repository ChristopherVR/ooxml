import { readFileSync } from 'node:fs';
import path from 'node:path';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { createDocument, diagramsIn, editDocxDiagram, loadDocx, saveDocx } from './index';

// Counts which SmartArt modules a load or a save imports: the reader (`diagram-resolve.ts`, the
// `diagram` area's loader and layout engine) and the writers of edits, generated drawings and the
// data of an inserted diagram.
const imported = vi.hoisted(() => new Set<string>());
vi.mock('./diagram-resolve', async (actual) => {
	imported.add('reader');
	return actual();
});
vi.mock('./diagram-save', async (actual) => {
	imported.add('edit writer');
	return actual();
});
vi.mock('./diagram-cache', async (actual) => {
	imported.add('drawing writer');
	return actual();
});
vi.mock('./diagram-data-xml', async (actual) => {
	imported.add('data writer');
	return actual();
});

beforeEach(() => imported.clear());

const fixture = (name: string) =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__', name)));

describe('Word loads its SmartArt code only for a document with a diagram', () => {
	it('a blank document loads and saves without the SmartArt reader or writers', async () => {
		const loaded = await loadDocx(await saveDocx(createDocument()));
		loaded.model.blocks.push({ type: 'paragraph', id: 'typed', runs: [{ text: 'Typed' }] });
		await saveDocx(loaded.model);
		expect([...imported]).toEqual([]);
	});

	it('a document with SmartArt reads it, and saves an edit with the writers', async () => {
		const loaded = await loadDocx(fixture('smartart-word.docx'));
		expect([...imported]).toEqual(['reader']);
		const diagram = diagramsIn(loaded.model.blocks)[0]!;
		expect(diagram.nodes.map((node) => node.text)).toContain('Alpha');
		const node = diagram.nodes[0]!;
		const edited = editDocxDiagram(diagram, { kind: 'text', nodeId: node.id, text: 'Changed' });
		Object.assign(diagram, edited.diagram);
		const saved = await loadDocx(await saveDocx(loaded.model));
		expect(imported).toContain('edit writer');
		expect(diagramsIn(saved.model.blocks)[0]!.nodes[0]!.text).toBe('Changed');
	});
});
