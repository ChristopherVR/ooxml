import { afterEach, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import type { VisioDocument } from 'ooxml-core/visio';
import { prepareWebfonts, resetWebfontSessionCache } from '../fonts/webfonts';
import { mountViewer } from './binding';
import { ViewerWebfonts } from './viewer-webfonts';

const links = () => document.head.querySelectorAll('link[id^="visio-viewer-webfonts"]');
const calibri = (family = 'Calibri'): VisioDocument => {
	const model = structuredClone(demoDocument);
	const shape = model.pages[0]!.shapes.find((item) => item.text.plainText)!;
	shape.text.fontFamily = family;
	for (const run of shape.text.runs) run.fontFamily = family;
	return model;
};

afterEach(() => {
	for (const link of links()) link.remove();
	resetWebfontSessionCache();
});

it('requests no webfont unless googleFonts is set', async () => {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, { document: calibri() });
	expect(viewer.element.googleFonts).toBeUndefined();
	await new Promise((resolve) => setTimeout(resolve, 0));
	expect(links()).toHaveLength(0);
	viewer.destroy();
	host.remove();
});

it('links the clone of the open drawing and redraws the page, keeping page and zoom', async () => {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, { document: calibri() });
	viewer.element.zoom = 1.5;
	const before = viewer.element.shadowRoot!.querySelector('svg.paper');
	viewer.element.googleFonts = { baseUrl: 'https://fonts.example.test/css2' };
	await vi.waitFor(() => expect(links()).toHaveLength(1));
	expect(links()[0]!.getAttribute('href')).toContain('family=Carlito');
	await vi.waitFor(() =>
		expect(viewer.element.shadowRoot!.querySelector('svg.paper')).not.toBe(before),
	);
	expect(viewer.element.zoom).toBe(1.5);
	expect(viewer.element.pageIndex).toBe(0);
	// The painted text names the clone after the drawing's own family.
	expect(
		viewer.element.shadowRoot!.querySelector('svg.paper text')?.getAttribute('font-family'),
	).toMatch(/^"Calibri", "Carlito"/u);
	viewer.destroy();
	expect(links()).toHaveLength(0);
	host.remove();
});

it('requests the clone of Calibri for a font that is drawn in it, and never its name', async () => {
	const base = 'https://fonts.example.test/css2';
	const requested = async (family: string, installed: readonly string[] = []) => {
		const model = calibri(family);
		model.pages = model.pages.slice(0, 1);
		const shape = model.pages[0]!.shapes.find((item) => item.text.fontFamily === family)!;
		model.pages[0]!.shapes = [shape];
		model.masters = [];
		const webfonts = new ViewerWebfonts(
			() => document,
			(options) =>
				prepareWebfonts({
					...options,
					timeoutMs: 1,
					isLocallyInstalled: (name) => installed.includes(name),
				}),
		);
		webfonts.option = { baseUrl: base };
		await webfonts.load(model);
		const href = document.getElementById(webfonts.linkId)?.getAttribute('href') ?? '';
		webfonts.remove();
		resetWebfontSessionCache();
		return new URL(href || base).searchParams.getAll('family').map((name) => name.split(':')[0]);
	};
	expect(await requested('Private Face')).toEqual(['Carlito']);
	expect(await requested('Private Face', ['Private Face'])).toEqual([]);
	expect(await requested('Private Face', ['Calibri'])).toEqual([]);
	// The browser says it has Helvetica, which is Arial.
	expect(await requested('Helvetica', ['Helvetica'])).toEqual(['Carlito']);
	expect(await requested('Helvetica Neue')).toEqual(['Carlito']);
	// A family of the catalogue comes under its own name, one with a clone as that.
	expect(await requested('Oswald')).toEqual(['Oswald']);
	expect(await requested('Georgia')).toEqual(['Gelasio']);
});
