import { EditorState, NodeSelection } from 'prosemirror-state';
import { expect, it } from 'vitest';
import { buildArrangeGroup, syncArrange } from './arrange-ribbon';
import { schema } from './schema';

it('enables page and margin alignment for one floating drawing', () => {
	const drawing = schema.node('image', { anchored: true, shape: '{}' });
	const doc = schema.node('doc', null, [schema.node('paragraph', null, [drawing])]);
	const state = EditorState.create({ doc, selection: NodeSelection.create(doc, 1) });
	const group = buildArrangeGroup();
	syncArrange(group, state, true, 'en', true);
	const align = group.querySelector<HTMLSelectElement>('select[data-arrange="align"]');
	expect(align?.disabled).toBe(false);
	expect(
		[...align!.options].filter((option) => option.disabled).map((option) => option.value),
	).toEqual(['selected', 'x', 'y']);
});

it('offers Edit Wrap Points for a floating drawing only', () => {
	const points = (attrs: Record<string, unknown>) => {
		const doc = schema.node('doc', null, [
			schema.node('paragraph', null, [schema.node('image', attrs)]),
		]);
		const state = EditorState.create({ doc, selection: NodeSelection.create(doc, 1) });
		const group = buildArrangeGroup();
		syncArrange(group, state, true, 'en', true);
		return group.querySelector<HTMLOptionElement>('[data-arrange="wrap"] option[value="points"]')!;
	};
	expect(points({ anchored: true, shape: '{}' }).disabled).toBe(false);
	expect(points({ anchored: false, shape: '{}' })).toMatchObject({
		disabled: true,
		title: 'Select a floating drawing.',
	});
	expect(points({ anchored: true, shape: '{}', vmlFloat: true }).disabled).toBe(true);
});
