// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createVsdx, parseVsdx } from 'ooxml-core/visio';
import { mountViewer } from './binding';

afterEach(() => document.body.replaceChildren());

/** Every `office-ui-*` tag under `root`, through shadow roots. */
function officeTags(root: ParentNode, tags = new Set<string>()): Set<string> {
	for (const node of root.querySelectorAll('*')) {
		if (node.localName.startsWith('office-ui-')) tags.add(node.localName);
		if (node.shadowRoot) officeTags(node.shadowRoot, tags);
	}
	return tags;
}

describe('<visio-viewer> shared controls', () => {
	it('defines every shared control a blank drawing renders', async () => {
		const host = document.createElement('div');
		document.body.append(host);
		const viewer = mountViewer(host, { document: await parseVsdx(await createVsdx()) });
		await new Promise((resolve) => setTimeout(resolve));
		const tags = officeTags(viewer.element.shadowRoot!);
		expect(tags.size).toBeGreaterThan(10);
		for (const tag of tags) expect(customElements.get(tag), tag).toBeDefined();
		viewer.destroy();
	});
});
