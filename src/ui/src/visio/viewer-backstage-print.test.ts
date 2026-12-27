// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

it('prints the drawing from a frame that cannot run script', () => {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, { document: demoDocument });
	const element = viewer.element;
	const print = vi.fn();
	// The frame's window prints; its page text is the drawing's own SVG.
	vi.spyOn(window, 'print').mockImplementation(print);
	element.openBackstage('print');
	const action = element.shadowRoot!.querySelector<HTMLElement>('[data-backstage-action="print"]');
	expect(action).not.toBeNull();
	action!.click();
	const frame = document.body.querySelector('iframe');
	expect(frame).not.toBeNull();
	const sandbox = frame!.getAttribute('sandbox') ?? '';
	expect(sandbox.split(/\s+/u)).not.toContain('allow-scripts');
	expect(sandbox.split(/\s+/u)).toEqual(
		expect.arrayContaining(['allow-same-origin', 'allow-modals']),
	);
});

it('previews and prints what prints, while the page keeps what shows', () => {
	const model = structuredClone(demoDocument);
	const page = model.pages[0]!;
	const on = (text: string, layer: string, shows: boolean) => {
		const shape = structuredClone(page.shapes[0]!);
		shape.id = text;
		shape.text.plainText = text;
		shape.text.runs = [];
		shape.layerIds = [layer];
		shape.hidden = !shows;
		shape.visibility = {
			layerHidden: !shows,
			guide: false,
			noShow: false,
			layerPrintSummary: 'unknown',
		};
		return shape;
	};
	page.shapes = [on('Prints', '0', false), on('Shows', '1', true)];
	page.connectors = [];
	page.layers = [
		{ id: '0', name: 'Prints', visible: false, printable: true, locked: false },
		{ id: '1', name: 'Shows', visible: true, printable: false, locked: false },
	];
	const host = document.createElement('div');
	document.body.append(host);
	const { element } = mountViewer(host, { document: model });
	const root = element.shadowRoot!;
	const words = (node: ParentNode) =>
		[...node.querySelectorAll('text')].map((text) => text.textContent);
	element.openBackstage('print');
	const preview = root.querySelector<HTMLElement & { pages: ParentNode[] }>(
		'office-ui-print-preview',
	)!;
	expect(words(preview.pages[0]!)).toEqual(['Prints']);
	root.querySelector<HTMLElement>('[data-backstage-action="print"]')!.click();
	const printed = document.body.querySelector('iframe')!.contentDocument!;
	expect(words(printed)).toEqual(['Prints']);
	// The printout has none of the marks of the editor.
	expect(printed.querySelector('[data-shape-id], [tabindex]')).toBeNull();
	expect(words(root.querySelector('.viewport')!)).toEqual(['Shows']);
});
