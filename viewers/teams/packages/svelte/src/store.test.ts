import { get } from 'svelte/store';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { mountTeamsElement } from 'teams-viewer';
import { svelteTeamsOptions } from './handlers';
import { teamsBlock, teamsBuildingBlocks, teamsState } from './store';

const LOCAL = { mode: 'local' as const, iceServers: [] };
const tick = (ms = 0): Promise<void> => new Promise((r) => setTimeout(r, ms));

afterEach(() => {
	document.body.replaceChildren();
	localStorage.clear();
});

describe('Svelte binding helpers', () => {
	it('read callbacks in the Svelte spelling or the shared one, and the class', () => {
		const onready = vi.fn();
		const onOpenFile = vi.fn();
		const options = svelteTeamsOptions({ workspaceId: 'a', class: 'host', onready, onOpenFile });
		expect(options.workspaceId).toBe('a');
		expect(options.className).toBe('host');
		expect(options.onReady).toBe(onready);
		expect(options.onOpenFile).toBe(onOpenFile);
	});

	it('teamsState and the teamsBlock action follow a mounted handle', async () => {
		const container = document.createElement('div');
		const channels = document.createElement('div');
		document.body.append(container, channels);
		const handle = mountTeamsElement(container, {
			workspaceId: 'svelte-state',
			userName: 'Ada',
			config: LOCAL,
		});
		await handle.element.updateComplete;
		const state = teamsState(handle);
		const seen = vi.fn();
		const stop = state.subscribe(seen);
		expect(get(state)?.user.name).toBe('Ada');
		const blocks = teamsBuildingBlocks(handle);
		const action = teamsBlock(channels, { blocks, kind: 'channels' });
		expect(channels.querySelector('office-ui-channel-list')).not.toBeNull();
		handle.disconnect();
		await handle.element.updateComplete;
		await tick();
		expect(seen).toHaveBeenLastCalledWith(null);
		action.destroy();
		expect(channels.childElementCount).toBe(0);
		stop();
		blocks.destroy();
		handle.destroy();
	});
});
