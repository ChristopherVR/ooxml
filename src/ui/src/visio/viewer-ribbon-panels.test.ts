// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { VisioCustomization } from 'ooxml-core/visio/ui';
import { mountViewer, type MountedViewer } from './binding';
import { createVsdxFixture } from './__fixtures__/fixture.mjs';
import { openRibbonTab } from './__fixtures__/full-ribbon';
import { emitRibbonAction } from './ribbon-action';

afterEach(() => document.body.replaceChildren());

type Control = HTMLElement & {
	disabled?: boolean;
	checked?: boolean;
	value?: unknown;
	options?: unknown;
	state?: unknown;
};

const CONTROLS =
	'[command], [data-menu], [data-check], [data-combo], [data-inline-size], office-ui-ribbon-group';

/** Everything a module or the viewer writes to the ribbon's controls, by tab. */
function snapshot(root: ShadowRoot): Record<string, string[]> {
	const tabs: Record<string, string[]> = {};
	for (const panel of root.querySelectorAll<HTMLElement>('.toolbar > [data-ribbon-tab]')) {
		tabs[panel.dataset.ribbonTab!] = [...panel.querySelectorAll<Control>(CONTROLS)].map((control) =>
			JSON.stringify([
				control.localName,
				[...control.attributes].map(({ name, value }) => `${name}=${value}`).sort(),
				control.disabled,
				control.checked,
				control.value,
				control.options,
				control.state,
			]),
		);
	}
	return tabs;
}

const builtTabs = (root: ShadowRoot) =>
	[...root.querySelectorAll<HTMLElement>('.toolbar > [data-ribbon-tab]')]
		.filter((panel) => panel.childElementCount > 0)
		.map((panel) => panel.dataset.ribbonTab);

/** Focus Tell me, which builds every tab still waiting (and renders the state into it). */
function buildAll(root: ShadowRoot): void {
	root.querySelector('.tell-me')!.dispatchEvent(new FocusEvent('focusin', { bubbles: true }));
}

interface Case {
	name: string;
	locale?: string;
	customization?: VisioCustomization;
}

function mount(options: Case = { name: 'default' }): { viewer: MountedViewer; root: ShadowRoot } {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, {
		...(options.customization ? { customization: options.customization } : {}),
	});
	if (options.locale) viewer.element.setAttribute('locale', options.locale);
	return { viewer, root: viewer.element.shadowRoot! };
}

/** Opens a drawing and leaves state behind that several modules write into the ribbon. */
async function drive(viewer: MountedViewer, root: ShadowRoot): Promise<void> {
	await viewer.element.load(await createVsdxFixture('Formatted shape'));
	const page = viewer.element.document!.pages[0]!;
	const shape = page.shapes[0]!;
	viewer.controller.selectShape({ id: shape.id, name: shape.name, pageId: page.id });
	emitRibbonAction(root, { type: 'tool', tool: 'connector' });
	emitRibbonAction(root, { type: 'grid' });
	emitRibbonAction(root, { type: 'sizePosition' });
	emitRibbonAction(root, { type: 'panZoom' });
	emitRibbonAction(root, { type: 'pane', pane: 'inspector' });
	// The selection's clipboard capture settles (refused here: no worker) before comparing.
	await new Promise((resolve) => setTimeout(resolve, 50));
}

describe('ribbon tabs built on first show', () => {
	it('builds Home only, then each tab the first time it opens', () => {
		const { viewer, root } = mount();
		expect(builtTabs(root)).toEqual(['home']);
		openRibbonTab(root, 'view');
		expect(builtTabs(root)).toEqual(['home', 'view']);
		// KeyTips come from the English labels, as when the whole ribbon was built at once.
		expect(root.querySelector<HTMLElement>('[command="presentation"]')!.dataset.keytip).toBe('PM');
		buildAll(root);
		expect(builtTabs(root)).toHaveLength(14);
		viewer.destroy();
	});

	it('builds the tab that opens first when the host removes Home', async () => {
		const { viewer, root } = mount({
			name: 'hidden home',
			customization: { ribbon: { hiddenTabs: ['home'] } },
		});
		// The shared ribbon shows Insert in its place; the panel is built as it shows.
		await Promise.resolve();
		expect(builtTabs(root)).toEqual(['home', 'insert']);
		expect(root.querySelector<HTMLElement>('#insert-panel')!.hidden).toBe(false);
		expect(root.querySelector('#insert-panel [command="pictures"]')).not.toBeNull();
		viewer.destroy();
	});

	const cases: Case[] = [
		{ name: 'English' },
		{ name: 'German', locale: 'de' },
		{ name: 'capabilities', customization: { capabilities: { copy: false, comment: false } } },
	];
	for (const options of cases)
		it(`gives a late tab the state an eagerly built one has (${options.name})`, async () => {
			// The reference builds every tab before anything happens, as the ribbon used to.
			const eager = mount(options);
			buildAll(eager.root);
			await drive(eager.viewer, eager.root);
			const lazy = mount(options);
			await drive(lazy.viewer, lazy.root);
			openRibbonTab(lazy.root, 'view');
			buildAll(lazy.root);
			const expected = snapshot(eager.root);
			const actual = snapshot(lazy.root);
			expect(Object.keys(actual)).toEqual(Object.keys(expected));
			for (const tab of Object.keys(expected))
				expect([tab, actual[tab]]).toEqual([tab, expected[tab]]);
			eager.viewer.destroy();
			lazy.viewer.destroy();
		}, 60_000);
});
