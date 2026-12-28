// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';
import { omissionsOf } from './render-svg';
import { loadVisioRibbonStrings } from './ribbon-locale';

// A page past the limit is slow to draw in jsdom: the renderer says so of the page `large` here.
vi.mock('./render-svg', async (original) => {
	const real = await original<typeof import('./render-svg')>();
	const renderValidatedPage: typeof real.renderValidatedPage = (model, page, options) => {
		const result = real.renderValidatedPage(model, page, options);
		return page.id === 'large' ? { ...result, warnings: [...result.warnings, NODES] } : result;
	};
	return { ...real, renderValidatedPage };
});

afterEach(() => document.body.replaceChildren());

const NODES = 'Some drawing content was omitted because it exceeds the safe rendering node limit.';
const NODES_DE =
	'Ein Teil des Zeichnungsinhalts wurde weggelassen, weil er die sichere Grenze für gezeichnete Elemente überschreitet.';

/** Two pages, the first of them past the limit. */
function drawing() {
	const model = structuredClone(demoDocument);
	const page = model.pages[0]!;
	model.pages = [
		{ ...page, id: 'large' },
		{ ...structuredClone(page), id: 'plain' },
	];
	return model;
}

it('says beside a page that shapes are missing from it, for as long as it shows', async () => {
	await loadVisioRibbonStrings('de');
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, { document: drawing() });
	const { element } = viewer;
	const notice = element.shadowRoot!.querySelector<HTMLElement>('.status-omitted')!;
	expect(notice.textContent).toBe(NODES);
	expect(notice.closest('office-ui-status-bar')).not.toBeNull();
	expect(notice.getAttribute('role')).toBe('status');

	const written = vi.fn();
	const observer = new MutationObserver(written);
	observer.observe(notice, { childList: true, characterData: true, subtree: true });
	element.controller.setZoom(1.5);
	element.controller.setZoom(2);
	await Promise.resolve();
	expect(written).not.toHaveBeenCalled();
	observer.disconnect();

	element.setAttribute('locale', 'de');
	expect(notice.textContent).toBe(NODES_DE);
	element.controller.setPage(1);
	expect(notice.textContent).toBe('');
	element.controller.setPage(0);
	expect(notice.textContent).toBe(NODES_DE);
	viewer.destroy();
});

it('counts missing shapes and texts as omissions, and no other warning', () => {
	const text = 'Text was omitted because it exceeded the safe layout complexity limit.';
	expect(omissionsOf([text, 'Text exceeds its saved text-box height.', NODES])).toEqual([
		NODES,
		text,
	]);
});
