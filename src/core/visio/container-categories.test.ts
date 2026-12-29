import { describe, expect, it, vi } from 'vitest';
import { admitsCategories, categoryNames } from './container-categories';

const verdict = (required: string, excluded: string, own: string | undefined) =>
	admitsCategories({ required: categoryNames(required)!, excluded: categoryNames(excluded)! }, () =>
		categoryNames(own),
	);

describe('container and list category rules', () => {
	it('reads names between semicolons', () => {
		expect(categoryNames(' Pumps; ;Valves ;')).toEqual(['Pumps', 'Valves']);
		expect(categoryNames(undefined)).toEqual([]);
		expect(categoryNames('a;'.repeat(6000))).toBeUndefined();
	});
	it.each([
		['Pumps;Valves', '', 'Valves', 'admitted'],
		['Pumps;Valves', '', 'Tanks', 'not-required'],
		['Pumps;Valves', '', undefined, 'not-required'],
		['', 'Spare;Retired', undefined, 'admitted'],
		['', 'Spare;Retired', 'Pumps', 'admitted'],
		['', 'Spare;Retired', 'Pumps;Spare', 'excluded'],
		['Pumps', 'Spare', 'Pumps;Spare', 'excluded'],
		['Pumps', '', 'pumps', 'not-required'],
		['', 'Spare', 'SPARE', 'admitted'],
	])('required %j, excluded %j, shape %j: %s', (required, excluded, own, expected) => {
		expect(verdict(required, excluded, own)).toBe(expected);
	});
	it('does not ask for the categories of a shape when there is no rule', () => {
		const categories = vi.fn(() => undefined);
		expect(admitsCategories({ required: [], excluded: [] }, categories)).toBe('admitted');
		expect(categories).not.toHaveBeenCalled();
	});
});
