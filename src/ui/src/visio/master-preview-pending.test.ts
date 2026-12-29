// The painters load once per page: @vitest-fresh-modules
import { expect, it, vi } from 'vitest';
import type { VisioMaster } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { loadSolidPainter } from './chart-painter';
import { masterPreview } from './shapes-document';

it('draws the preview of a master with a bevel again when the code for it has loaded', async () => {
	const shape = structuredClone(demoDocument.pages[0]!.shapes[0]!);
	shape.style = { ...shape.style, bevel: { type: 5, width: 0.1, height: 0.1 } };
	const master: VisioMaster = {
		id: '2',
		name: 'Beveled',
		width: 20,
		height: 20,
		rootCount: 1,
		oneDimensional: false,
		shapes: [shape],
	};
	const svg = masterPreview(master)!;
	const view = svg.getAttribute('viewBox');
	expect(svg.querySelector('[data-solid-pending]')).not.toBeNull();
	expect(svg.querySelector('image')).toBeNull();
	await loadSolidPainter();
	await vi.waitFor(() => expect(svg.querySelector('image')).not.toBeNull());
	expect(svg.querySelector('[data-solid-pending]')).toBeNull();
	expect(svg.getAttribute('viewBox')).toBe(view);
});
