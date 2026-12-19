import { createWorkbook } from 'ooxml-core/xlsx';
import { expect, it, vi } from 'vitest';
import { createTestContext } from '../commands/test-support';
import { listBox } from './fields';

it('keeps the active option reference in sync when the choices are replaced', () => {
	const changed = vi.fn();
	const list = listBox(createTestContext(createWorkbook()), 'Options', changed);
	const a = ['a', 'A'] as const;
	const b = ['b', 'B'] as const;
	const active = () => list.element.getAttribute('aria-activedescendant');
	const option = () => list.element.querySelector('[role="option"][aria-selected="true"]');

	list.setItems([a, b]);
	list.select('a');
	const firstId = active();
	expect(firstId).toBe(option()?.id);
	list.setItems([b, a]);
	expect(list.value()).toBe('a');
	expect(active()).toBe(option()?.id);
	expect(active()).not.toBe(firstId);
	expect(changed).toHaveBeenCalledOnce();

	list.setItems([b]);
	expect(list.value()).toBeUndefined();
	expect(active()).toBeNull();
	expect(option()).toBeNull();
	list.select('b');
	expect(active()).toBe(option()?.id);
	list.setItems([]);
	expect(active()).toBeNull();
});
