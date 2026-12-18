import { afterEach, expect, it } from 'vitest';
import { createTeamsBlocks, mountTeams } from './index';

const LOCAL = { mode: 'local' as const, iceServers: [] };
const tick = (ms = 0): Promise<void> => new Promise((r) => setTimeout(r, ms));

afterEach(() => {
	document.body.replaceChildren();
	localStorage.clear();
});

it('mountTeams returns the handle, and building blocks follow it', async () => {
	const container = document.createElement('div');
	const channels = document.createElement('div');
	document.body.append(container, channels);
	const mounted = mountTeams(container, {
		workspaceId: 'vanilla-handle',
		userName: 'Ada',
		config: LOCAL,
	});
	await mounted.element.updateComplete;
	const blocks = createTeamsBlocks(mounted);
	blocks.mount('channels', channels);
	expect(mounted.getState()?.user.name).toBe('Ada');
	expect(channels.querySelector('office-ui-channel-list')).not.toBeNull();
	mounted.client!.createChannel('Ops');
	await tick(10);
	const ops = mounted.getState()!.channels.find((c) => c.name === 'Ops')!;
	expect(mounted.selectChannel(ops.id)).toBe(true);
	await mounted.send({ text: 'hi' });
	await tick(10);
	expect(mounted.getState()!.messages.some((m) => m.text === 'hi')).toBe(true);
	blocks.destroy();
	mounted.destroy();
});
