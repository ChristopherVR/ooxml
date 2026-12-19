// @vitest-environment jsdom
import { render } from 'lit';
import { describe, expect, it, vi } from 'vitest';
import { loadTeamsMessages, teamsI18n } from '../i18n/translator';
import { settingsSearch } from './settings-search';

describe('OpenTeams settings search', () => {
	it('matches accentless, composed and decomposed French text without changing the result label', async () => {
		await loadTeamsMessages('fr');
		const root = document.createElement('div');
		const select = vi.fn();
		for (const query of ['ACCESSIBILITE THEME', 'Th\u00e8me', 'The\u0300me']) {
			render(settingsSearch(query, select, teamsI18n('fr')), root);
			const buttons = root.querySelectorAll('button');
			expect(buttons).toHaveLength(1);
			expect(buttons[0]?.querySelector('strong')?.textContent).toBe('Th\u00e8me');
		}
		root.querySelector('button')?.click();
		expect(select).toHaveBeenCalledWith(expect.objectContaining({ category: 'appearance' }));
		render(settingsSearch('zzzz theme', select, teamsI18n('fr')), root);
		expect(root.querySelector('button')).toBeNull();
	});

	it('continues to match Simplified Chinese text', async () => {
		await loadTeamsMessages('zh-CN');
		const i18n = teamsI18n('zh-CN');
		const root = document.createElement('div');
		render(settingsSearch(i18n.t('settings.fileOpen'), vi.fn(), i18n), root);
		expect(root.querySelector('strong')?.textContent).toBe(i18n.t('settings.fileOpen'));
	});
});
