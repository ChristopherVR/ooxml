import { describe, expect, it } from 'vitest';

import { translationsEn } from '../i18n';
import {
	COMMAND_SEARCH_ENTRIES,
	commandSearchLabel,
	filterCommands,
	RIBBON_COMMAND_SEARCH_ENTRIES,
	RIBBON_GROUPS,
} from './index';

const t = (key: string): string => translationsEn[key] ?? key;
const labels = (query: string) =>
	filterCommands(query, t).map((entry) => commandSearchLabel(entry, t));
const commands = (query: string) => filterCommands(query, t).map((entry) => entry.command);

describe('Tell me command search', () => {
	it.each(['font', 'layout', 'new slide', 'transition', 'picture'])(
		'finds commands for "%s"',
		(query) => {
			expect(labels(query).length).toBeGreaterThan(0);
		},
	);

	it('ranks the command named by the query first', () => {
		expect(labels('new slide')[0]?.toLowerCase()).toBe('new slide');
		expect(commands('layout')).toContain('ribbon:home.slides.layout');
		expect(labels('font')).toContain('Bold');
	});

	it('finds pictures through their synonyms and terms', () => {
		expect(commands('picture')).toContain('insert.image');
		expect(commands('photo').length).toBeGreaterThan(0);
	});

	it('covers every control on the fixed ribbon tabs, and no contextual tab', () => {
		const fixed = RIBBON_GROUPS.filter((group) =>
			RIBBON_COMMAND_SEARCH_ENTRIES.some((entry) =>
				entry.command.startsWith(`ribbon:${group.id}.`),
			),
		);
		expect(fixed.length).toBeGreaterThan(40);
		const ids = new Set(COMMAND_SEARCH_ENTRIES.map((entry) => entry.command));
		for (const group of fixed) {
			for (const control of group.controls) {
				expect(ids.has(`ribbon:${control.id}`), control.id).toBe(true);
			}
		}
		expect([...ids].some((id) => id.startsWith('ribbon:shapeFormat.'))).toBe(false);
	});

	it('shows each label once and caps the list', () => {
		const found = labels('a');
		expect(found.length).toBeLessThanOrEqual(10);
		expect(new Set(found.map((label) => label.toLowerCase())).size).toBe(found.length);
	});

	it('shows no catalogue documentation notes', () => {
		for (const entry of RIBBON_COMMAND_SEARCH_ENTRIES) {
			expect(commandSearchLabel(entry, t)).not.toMatch(/\(/u);
		}
	});
});
