import { describe, expect, it } from 'vitest';
import { CONTROL_DEFINERS, registerControls } from './controls';

/** A registry that only records the tags defined in it, so the window's registry is untouched. */
function recordingRegistry(): { registry: CustomElementRegistry; tags: string[] } {
	const tags: string[] = [];
	const defined = new Map<string, CustomElementConstructor>();
	const registry = {
		get: (tag: string) => defined.get(tag),
		define: (tag: string, ctor: CustomElementConstructor) => {
			tags.push(tag);
			defined.set(tag, ctor);
		},
	} as unknown as CustomElementRegistry;
	return { registry, tags };
}

const CHART_EDITING = ['office-ui-chart-format-pane', 'office-ui-chart-data-sheet'];

describe('registerControls', () => {
	it('defines every control but the chart editing ones, which load with a chart', () => {
		const { registry, tags } = recordingRegistry();
		registerControls(registry);
		const all = CONTROL_DEFINERS.map((define) => define.tag);
		expect(new Set(tags)).toEqual(new Set(all.filter((tag) => !CHART_EDITING.includes(tag))));
	});

	it('still lists the chart editing controls among the entry definers', () => {
		const tags = CONTROL_DEFINERS.map((define) => define.tag);
		for (const tag of CHART_EDITING) expect(tags).toContain(tag);
	});
});
