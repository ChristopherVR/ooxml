import { expect, it } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { ViewerController } from './controller';
import { ViewerCanvas } from './viewer-canvas';

it('keeps the visible SVG for an unrelated page update and redraws a changed background', () => {
	const controller = new ViewerController();
	const viewport = document.createElement('div');
	const notes = document.createElement('ul');
	const inspector = document.createElement('div');
	inspector.append(document.createElement('div'));
	const canvas = new ViewerCanvas(viewport, notes, document.createElement('div'), inspector);
	try {
		const document = structuredClone(demoDocument);
		const page = document.pages[0]!;
		const other = { ...page, id: 'other', name: 'Other', shapes: [], connectors: [] };
		const initial = { ...controller.state, document: { ...document, pages: [page, other] } };
		expect(canvas.render(initial)).toBe(true);
		const first = viewport.firstElementChild;
		expect(first?.localName).toBe('svg');

		const revised = {
			...initial,
			document: {
				...initial.document,
				pages: [page, { ...other, name: 'Renamed' }],
				diagnostics: [{ code: 'test', message: 'Other page changed.', severity: 'info' as const }],
			},
		};
		expect(canvas.render(revised)).toBe(false);
		expect(viewport.firstElementChild).toBe(first);
		expect(notes.textContent).toContain('Other page changed.');

		const foreground = { ...page, backgroundPageId: other.id };
		const background = { ...other, isBackground: true };
		const layered = { ...document, pages: [foreground, background] };
		expect(canvas.render({ ...initial, document: layered })).toBe(true);
		const withBackground = viewport.firstElementChild;
		const changed = { ...layered, pages: [foreground, { ...background, name: 'Changed' }] };
		expect(canvas.render({ ...initial, document: changed })).toBe(true);
		expect(viewport.firstElementChild).not.toBe(withBackground);
	} finally {
		canvas.dispose();
		controller.destroy();
	}
});
