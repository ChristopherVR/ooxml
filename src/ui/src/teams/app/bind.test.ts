import { afterEach, describe, expect, it, vi } from 'vitest';
import { bindTeams, mountTeamsElement, pickTeamsProps, type TeamsElementProps } from './bind';
import { defineTeamsApp, type TeamsApp } from './teams-app';

function element(): TeamsApp {
	defineTeamsApp();
	return document.createElement('teams-app') as TeamsApp;
}

describe('pickTeamsProps', () => {
	it('keeps provided values, an explicit null config, and drops undefined and handlers', () => {
		expect(
			pickTeamsProps({ workspaceId: 'acme', userName: undefined, config: null, className: 'a b' }),
		).toEqual({ workspaceId: 'acme', config: null, className: 'a b' });
		expect(pickTeamsProps({ className: '' })).toEqual({});
	});
});

describe('bindTeams', () => {
	it('applies props, swaps the host class list and re-applies only what changed', () => {
		const el = element();
		const binding = bindTeams(el, () => ({}));
		binding.update({ workspaceId: 'acme', userName: 'Ada', className: 'one two' });
		expect(el.workspaceId).toBe('acme');
		expect(el.userName).toBe('Ada');
		expect(el.className).toBe('one two');
		el.userName = 'edited in the element';
		binding.update({ workspaceId: 'acme', userName: 'Ada', className: 'two three' });
		expect(el.userName).toBe('edited in the element');
		expect([...el.classList]).toEqual(['two', 'three']);
		binding.update({ workspaceId: 'acme', userName: 'Ada' });
		expect(el.classList.length).toBe(0);
		binding.destroy();
	});

	it('calls the latest handlers with (detail, event) for open-file and stops on destroy', () => {
		const el = element();
		const first = vi.fn();
		const latest = vi.fn();
		let handlers = { onOpenFile: first };
		const binding = bindTeams(el, () => handlers);
		handlers = { onOpenFile: latest };
		const detail = { name: 'a.xlsx' };
		const event = new CustomEvent('teams-open-file', { detail, cancelable: true });
		el.dispatchEvent(event);
		expect(first).not.toHaveBeenCalled();
		expect(latest).toHaveBeenCalledWith(detail, event);
		binding.destroy();
		el.dispatchEvent(new CustomEvent('teams-open-file', { detail }));
		expect(latest).toHaveBeenCalledOnce();
	});
});

describe('locale', () => {
	it('is a shared prop: picked from the framework, applied to the element and reset when removed', () => {
		expect(pickTeamsProps({ locale: 'de', userName: undefined })).toEqual({ locale: 'de' });
		const el = element();
		const binding = bindTeams(el, () => ({}));
		binding.update({ locale: 'de' });
		expect(el.locale).toBe('de');
		binding.update({ locale: 'zh-CN' });
		expect(el.locale).toBe('zh-CN');
		binding.update({});
		expect(el.locale).toBe('');
		binding.destroy();
	});
});

describe('theme', () => {
	const mount = async (props: TeamsElementProps) => {
		const host = document.body.appendChild(document.createElement('div'));
		const mounted = mountTeamsElement(host, props);
		await mounted.element.updateComplete;
		return mounted;
	};
	const who = {
		workspaceId: 'themed',
		userName: 'Ada',
		userId: 'ada',
		config: { mode: 'local' as const, iceServers: [] },
	};
	const shown = (el: TeamsApp) => el.getAttribute('data-office-theme');
	const pick = async (el: TeamsApp, theme: string) => {
		el.settingsOpen = true;
		await el.updateComplete;
		el.shadowRoot!.querySelector('teams-settings')!.dispatchEvent(
			new CustomEvent('teams-settings-theme', { detail: { theme } }),
		);
	};
	afterEach(() => {
		document.body.replaceChildren();
		localStorage.clear();
	});

	it('wins over the saved theme without replacing it, and hands back when removed', async () => {
		localStorage.setItem('teams:theme:themed:ada', 'dark');
		const { element, update, destroy } = await mount({ ...who, theme: 'light' });
		const { client } = element;
		expect(shown(element)).toBe('light');
		update({ ...who, theme: 'auto' });
		expect(shown(element)).toBeNull();
		update(who);
		expect(shown(element)).toBe('dark');
		expect(element.hasAttribute('host-theme')).toBe(false);
		expect(localStorage.getItem('teams:theme:themed:ada')).toBe('dark');
		await element.updateComplete;
		expect(element.client).toBe(client);
		destroy();
	});

	it('stays through a restart, and what the person picks meanwhile applies once it is removed', async () => {
		const { element, update, destroy } = await mount({ ...who, theme: 'light' });
		await pick(element, 'dark');
		expect(shown(element)).toBe('dark');
		// A re-render with the same prop leaves the choice; a new host theme wins again.
		update({ ...who, theme: 'light' });
		expect(shown(element)).toBe('dark');
		update({ ...who, theme: 'auto' });
		update({ ...who, theme: 'light' });
		expect(shown(element)).toBe('light');
		element.disconnect();
		element.connect();
		await element.updateComplete;
		expect(shown(element)).toBe('light');
		update(who);
		expect(shown(element)).toBe('dark');
		destroy();
	});

	it('leaves a host that drives host-theme and theme on the element alone', async () => {
		localStorage.setItem('teams:theme:themed:ada', 'dark');
		const el = element();
		el.setAttribute('host-theme', '');
		el.theme = 'light';
		const binding = bindTeams(el, () => ({}));
		binding.update(who);
		document.body.append(el);
		await el.updateComplete;
		binding.update({ ...who, locale: 'de' });
		expect(el.hasAttribute('host-theme')).toBe(true);
		expect(shown(el)).toBe('light');
		binding.destroy();
		el.remove();
	});
});
