// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { history } from 'prosemirror-history';
import { createDocument, loadDocx, saveDocx } from 'ooxml-core/docx';
import { rejectAllChanges } from 'ooxml-core/docx/ui';
import { docToModel, modelToDoc } from './model-adapter';
import { PageController, type PageControllerHost } from './page-controller';
import { trackChangesPlugin } from './track-changes-mode';

// The snapshot of a tracked page setup change (`w:sectPrChange`) holds the whole `w:pgSz` or `w:pgMar` Word would
// have written before the change, so rejecting it restores the page it came from. Driven through the Layout tab's
// controller on a portrait Letter document.

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});

async function open() {
	const loaded = await loadDocx(await saveDocx(createDocument()));
	const view = new EditorView(document.body.appendChild(document.createElement('div')), {
		state: EditorState.create({
			doc: modelToDoc(loaded.model),
			plugins: [
				history(),
				trackChangesPlugin(
					() => 'Reviewer',
					() => true,
				),
			],
		}),
	});
	views.push(view);
	const model = () => docToModel(view.state.doc, loaded.model);
	const pages = new PageController({
		view: () => view,
		model,
		canEditOutsideBody: () => true,
		canEditPageSetup: () => true,
		canEditHeadersFooters: () => true,
	} as unknown as PageControllerHost);
	return { loaded, view, model, pages };
}
const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
const element = (xml: string, name: string) => new RegExp(`<w:${name}\\b[^>]*>`).exec(xml)?.[0];
const change = (xml: string) => /<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/.exec(xml)?.[0] ?? '';

describe('the snapshot of a tracked page setup change', () => {
	it('holds the portrait page for an orientation change and rejects back to it', async () => {
		const session = await open();
		expect(session.model().sections?.at(-1)).toMatchObject({
			pageWidthTwips: 12240,
			pageHeightTwips: 15840,
		});
		session.pages.changePageSetup('orientation', 'landscape');
		const xml = await documentXml(await session.loaded.save(session.model()));
		const previous = element(change(xml), 'pgSz');
		expect(previous).toContain('w:w="12240"');
		expect(previous).toContain('w:h="15840"');
		expect(previous).not.toContain('w:orient');
		expect(element(xml.replace(change(xml), ''), 'pgSz')).toMatch(/w:orient="landscape"/);
		expect(rejectAllChanges(session.view)).toBe(true);
		expect(session.model().sections?.at(-1)).toMatchObject({
			orientation: 'portrait',
			pageWidthTwips: 12240,
			pageHeightTwips: 15840,
		});
	});
	it('holds the Letter page for a page size change and rejects back to it', async () => {
		const session = await open();
		session.pages.changePageSetup('size', 'a4');
		const xml = await documentXml(await session.loaded.save(session.model()));
		expect(element(xml.replace(change(xml), ''), 'pgSz')).toContain('w:w="11906"');
		const previous = element(change(xml), 'pgSz');
		expect(previous).toContain('w:w="12240"');
		expect(previous).toContain('w:h="15840"');
		expect(rejectAllChanges(session.view)).toBe(true);
		expect(session.model().sections?.at(-1)).toMatchObject({
			pageWidthTwips: 12240,
			pageHeightTwips: 15840,
		});
	});

	it('holds the whole w:pgMar for a margin change and rejects back to it', async () => {
		const session = await open();
		session.pages.changePageSetup('margin', 'narrow');
		const xml = await documentXml(await session.loaded.save(session.model()));
		expect(element(xml.replace(change(xml), ''), 'pgMar')).toContain('w:top="720"');
		const previous = element(change(xml), 'pgMar');
		for (const side of ['top', 'right', 'bottom', 'left'])
			expect(previous, side).toContain(`w:${side}="1440"`);
		expect(previous).toContain('w:header="720"');
		expect(rejectAllChanges(session.view)).toBe(true);
		expect(session.model().sections?.at(-1)).toMatchObject({
			marginTopTwips: 1440,
			marginLeftTwips: 1440,
		});
	});
});
